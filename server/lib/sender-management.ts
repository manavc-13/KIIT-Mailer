// Shared add / edit / verify logic for sender accounts, used by both the admin routes
// (/api/admin/senders) and the self-service routes (/api/senders). Permission checks live in
// the routes; this module only validates input and does the work.
//
// App passwords are write-only: they are verified against Gmail, sealed with AES-256-GCM
// (AAD = account id) and never returned in any response.
import type { Context } from 'hono';
import crypto from 'node:crypto';
import { eq } from 'drizzle-orm';
import { z } from 'zod';
import { db, schema } from '../db/client.js';
import type { AppEnv, UserRow } from '../types.js';
import { badRequest, conflict, notFound } from './http.js';
import { audit } from './audit.js';
import { seal } from './crypto.js';
import type { SenderRow } from './access.js';
import { decryptAppPassword, normalizeAppPassword, verifySmtpLogin } from './senders.js';
import { MAX_REPLY_TO, isKiitEmail, isValidEmail, parseReplyTo } from '../../shared/text.js';

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const KiitEmail = z.string().trim().toLowerCase().max(320)
  .refine(isValidEmail, 'Enter a valid email address.')
  .refine(isKiitEmail, 'Sender accounts must be @kiit.ac.in addresses.');
const DisplayName = z.string().trim().min(1, 'Enter a display name.').max(120, 'Keep the display name under 120 characters.');
/** One or more Reply-To addresses ("a@x, b@y"); stored normalized, or null when empty. */
const ReplyTo = z.string().max(4000, 'The reply-to list is too long.')
  .superRefine((v, ctx) => {
    const { addresses, invalid } = parseReplyTo(v);
    if (invalid.length) ctx.addIssue({ code: 'custom', message: `Not a valid reply-to address: ${invalid.slice(0, 3).join(', ')}.` });
    else if (addresses.length > MAX_REPLY_TO) ctx.addIssue({ code: 'custom', message: `Add at most ${MAX_REPLY_TO} reply-to addresses.` });
  })
  .transform(v => parseReplyTo(v).value)
  .nullable();
const DailyLimit = z.number().int('The daily limit must be a whole number.').min(1, 'The daily limit must be at least 1.')
  .max(2000, 'Google Workspace accounts can send to at most 2,000 recipients a day.');
const Theme = z.enum(['heritage', 'meridian', 'letterhead', 'slate', 'plain']);
const SignatureHtml = z.string().max(200_000, 'The signature is too large.').nullable();
const AppPassword = z.string().max(64);

export const CreateSenderSchema = z.object({
  email: KiitEmail, displayName: DisplayName, replyTo: ReplyTo.optional(), appPassword: AppPassword,
  dailyLimit: DailyLimit.optional(), defaultTheme: Theme.optional(),
  signatureHtml: SignatureHtml.optional(), signatureDoc: z.unknown().optional(),
});
export const UpdateSenderSchema = z.object({
  displayName: DisplayName.optional(), replyTo: ReplyTo.optional(), appPassword: AppPassword.optional(),
  dailyLimit: DailyLimit.optional(), defaultTheme: Theme.optional(),
  signatureHtml: SignatureHtml.optional(), signatureDoc: z.unknown().optional(), disabled: z.boolean().optional(),
});
export const TestCredentialsSchema = z.object({ email: KiitEmail, appPassword: AppPassword });

export type CreateSenderInput = z.infer<typeof CreateSenderSchema>;
export type UpdateSenderInput = z.infer<typeof UpdateSenderSchema>;

export async function loadSender(id: string): Promise<SenderRow> {
  if (!UUID_RE.test(id)) throw notFound('Sender account not found.');
  const [row] = await db.select().from(schema.senderAccounts).where(eq(schema.senderAccounts.id, id)).limit(1);
  if (!row) throw notFound('Sender account not found.');
  return row;
}

function cleanPassword(raw: string): string {
  const n = normalizeAppPassword(raw);
  if (!n.ok) throw badRequest(n.error, { field: 'appPassword' });
  return n.value;
}

/** Signs in to Gmail with the given credentials; never stores anything. */
export async function testCredentials(email: string, appPassword: string): Promise<{ ok: true } | { ok: false; error: string }> {
  const n = normalizeAppPassword(appPassword);
  if (!n.ok) return { ok: false, error: n.error };
  return verifySmtpLogin(email, n.value);
}

/**
 * Adds an account owned by `actor` after a successful Gmail sign-in.
 * `duplicateMessage` lets self-service callers explain what to do when the mailbox already exists
 * (without revealing who added it).
 */
export async function createSender(
  c: Context<AppEnv>, actor: UserRow, input: CreateSenderInput, duplicateMessage: string,
): Promise<SenderRow> {
  const [dupe] = await db.select({ id: schema.senderAccounts.id }).from(schema.senderAccounts)
    .where(eq(schema.senderAccounts.email, input.email)).limit(1);
  if (dupe) throw conflict(duplicateMessage);

  const appPassword = cleanPassword(input.appPassword);
  const check = await verifySmtpLogin(input.email, appPassword);
  if (!check.ok) throw badRequest(check.error, { field: 'appPassword' });

  const id = crypto.randomUUID();
  const sealed = seal(appPassword, id);
  let row: SenderRow;
  try {
    [row] = await db.insert(schema.senderAccounts).values({
      id,
      email: input.email,
      displayName: input.displayName,
      replyTo: input.replyTo ?? null,
      appPasswordEnc: sealed.enc,
      appPasswordIv: sealed.iv,
      appPasswordTag: sealed.tag,
      keyVersion: sealed.keyVersion,
      appPasswordHint: appPassword.slice(-4),
      dailyLimit: input.dailyLimit ?? 2000,
      defaultTheme: input.defaultTheme ?? 'heritage',
      signatureHtml: input.signatureHtml ?? null,
      signatureDoc: input.signatureDoc ?? null,
      lastVerifiedAt: new Date(),
      lastVerifyError: null,
      createdBy: actor.id,
    }).returning();
  } catch (e) {
    const err = e as { code?: string; cause?: { code?: string } };
    if (err?.code === '23505' || err?.cause?.code === '23505') throw conflict(duplicateMessage);
    throw e;
  }
  await audit(c, 'sender.create', {
    targetType: 'sender_account', targetId: id,
    meta: { email: row.email, displayName: row.displayName, dailyLimit: row.dailyLimit, defaultTheme: row.defaultTheme, by: actor.role },
  });
  return row;
}

/** Applies an edit. `allowDisable` is false for self-service: enabling/disabling stays an admin decision. */
export async function updateSender(
  c: Context<AppEnv>, row: SenderRow, input: UpdateSenderInput, opts: { allowDisable: boolean },
): Promise<SenderRow> {
  if (input.disabled !== undefined && !opts.allowDisable && input.disabled !== row.disabled) {
    throw badRequest('Only an administrator can enable or disable a sender account.');
  }
  const set: Partial<typeof schema.senderAccounts.$inferInsert> = {};
  const changed: string[] = [];

  if (input.displayName !== undefined && input.displayName !== row.displayName) { set.displayName = input.displayName; changed.push('displayName'); }
  if (input.replyTo !== undefined && input.replyTo !== row.replyTo) { set.replyTo = input.replyTo; changed.push('replyTo'); }
  if (input.dailyLimit !== undefined && input.dailyLimit !== row.dailyLimit) { set.dailyLimit = input.dailyLimit; changed.push('dailyLimit'); }
  if (input.defaultTheme !== undefined && input.defaultTheme !== row.defaultTheme) { set.defaultTheme = input.defaultTheme; changed.push('defaultTheme'); }
  if (input.signatureHtml !== undefined) { set.signatureHtml = input.signatureHtml; changed.push('signature'); }
  if (input.signatureDoc !== undefined) { set.signatureDoc = input.signatureDoc ?? null; if (!changed.includes('signature')) changed.push('signature'); }

  let rotated = false;
  if (input.appPassword !== undefined && input.appPassword.trim() !== '') {
    const appPassword = cleanPassword(input.appPassword);
    const check = await verifySmtpLogin(row.email, appPassword);
    if (!check.ok) throw badRequest(check.error, { field: 'appPassword' });
    const sealed = seal(appPassword, row.id);
    Object.assign(set, {
      appPasswordEnc: sealed.enc, appPasswordIv: sealed.iv, appPasswordTag: sealed.tag, keyVersion: sealed.keyVersion,
      appPasswordHint: appPassword.slice(-4), lastVerifiedAt: new Date(), lastVerifyError: null,
    });
    rotated = true;
  }
  const disabledChanged = opts.allowDisable && input.disabled !== undefined && input.disabled !== row.disabled;
  if (disabledChanged) set.disabled = input.disabled;

  if (Object.keys(set).length) {
    set.updatedAt = new Date();
    await db.update(schema.senderAccounts).set(set).where(eq(schema.senderAccounts.id, row.id));
  }
  const target = { targetType: 'sender_account', targetId: row.id };
  if (changed.length) {
    const values: Record<string, unknown> = {};
    for (const k of changed) if (k !== 'signature') values[k] = (set as Record<string, unknown>)[k];
    await audit(c, 'sender.update', { ...target, meta: { email: row.email, changed, values } });
  }
  if (rotated) await audit(c, 'sender.password_rotated', { ...target, meta: { email: row.email } });
  if (disabledChanged) await audit(c, input.disabled ? 'sender.disable' : 'sender.enable', { ...target, meta: { email: row.email } });

  return loadSender(row.id);
}

/** Re-tests the stored App Password and records the outcome. */
export async function verifySender(
  c: Context<AppEnv>, row: SenderRow,
): Promise<{ result: { ok: true } | { ok: false; error: string }; row: SenderRow }> {
  let result: { ok: true } | { ok: false; error: string };
  try {
    result = await verifySmtpLogin(row.email, decryptAppPassword(row));
  } catch {
    result = { ok: false, error: 'The stored App Password could not be decrypted (the server encryption key may have changed). Enter the App Password again.' };
  }
  await db.update(schema.senderAccounts)
    .set(result.ok ? { lastVerifiedAt: new Date(), lastVerifyError: null } : { lastVerifyError: result.error })
    .where(eq(schema.senderAccounts.id, row.id));
  await audit(c, 'sender.verify', {
    targetType: 'sender_account', targetId: row.id,
    meta: { email: row.email, ok: result.ok, ...(result.ok ? {} : { error: result.error }) },
  });
  return { result, row: await loadSender(row.id) };
}
