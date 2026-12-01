// Authorization helpers for sender accounts.
//
// Who can SEND from an account:
//   admins  -> any enabled account
//   senders -> accounts they added themselves (sender_accounts.created_by) plus accounts an
//              admin allotted to them (user_sender_access)
// Who can EDIT an account: admins, and the user who added it.
import { and, eq, or, inArray } from 'drizzle-orm';
import { db, schema } from '../db/client.js';
import { forbidden, notFound } from './http.js';
import type { UserRow } from '../types.js';

export type SenderRow = typeof schema.senderAccounts.$inferSelect;

/** The user added this account themselves. */
export function ownsSender(user: Pick<UserRow, 'id'>, row: Pick<SenderRow, 'createdBy'>): boolean {
  return !!row.createdBy && row.createdBy === user.id;
}

/** The user may edit this account (display name, signature, App Password, ...). */
export function canManageSender(user: Pick<UserRow, 'id' | 'role'>, row: Pick<SenderRow, 'createdBy'>): boolean {
  return user.role === 'admin' || ownsSender(user, row);
}

/**
 * Accounts (enabled or not) a user can see: everything for admins; for senders, the ones they
 * added plus the ones allotted to them.
 */
export async function visibleSenderRows(user: UserRow, opts: { enabledOnly: boolean }): Promise<SenderRow[]> {
  const enabled = opts.enabledOnly ? eq(schema.senderAccounts.disabled, false) : undefined;
  if (user.role === 'admin') {
    return db.select().from(schema.senderAccounts).where(enabled);
  }
  const grants = await db.select({ id: schema.userSenderAccess.senderAccountId })
    .from(schema.userSenderAccess).where(eq(schema.userSenderAccess.userId, user.id));
  const granted = grants.map(g => g.id);
  const mine = eq(schema.senderAccounts.createdBy, user.id);
  const visible = granted.length ? or(mine, inArray(schema.senderAccounts.id, granted)) : mine;
  return db.select().from(schema.senderAccounts).where(enabled ? and(visible, enabled) : visible);
}

/**
 * Returns the sender account if `user` may send from it (see the rules at the top of this file).
 * Throws 403/404 otherwise.
 */
export async function assertSenderAccess(user: UserRow, senderAccountId: string): Promise<SenderRow> {
  const [acct] = await db.select().from(schema.senderAccounts).where(eq(schema.senderAccounts.id, senderAccountId)).limit(1);
  if (!acct) throw notFound('Sender account not found.');
  if (acct.disabled) throw forbidden('This sender account is disabled.');
  if (user.role === 'admin' || ownsSender(user, acct)) return acct;
  const [grant] = await db.select().from(schema.userSenderAccess)
    .where(and(eq(schema.userSenderAccess.userId, user.id), eq(schema.userSenderAccess.senderAccountId, senderAccountId)))
    .limit(1);
  if (!grant) throw forbidden('You are not allowed to send from this account.');
  return acct;
}

/** Today's date in Asia/Kolkata as YYYY-MM-DD (quota day boundary). */
export function quotaDay(d = new Date()): string {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Kolkata', year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
}
