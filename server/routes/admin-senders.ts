// /api/admin/senders: admins see and manage every @kiit.ac.in sender account, including the
// ones senders added themselves. The add/edit/verify logic is shared with the self-service
// routes (server/lib/sender-management.ts).
import { Hono } from 'hono';
import { asc, inArray } from 'drizzle-orm';
import { db, schema } from '../db/client.js';
import type { AppEnv, UserRow } from '../types.js';
import { body } from '../lib/http.js';
import { me } from '../lib/session.js';
import type { SenderRow } from '../lib/access.js';
import { toSenderAccountAdmin, usageToday } from '../lib/senders.js';
import {
  CreateSenderSchema, TestCredentialsSchema, UpdateSenderSchema,
  createSender, loadSender, testCredentials, updateSender, verifySender,
} from '../lib/sender-management.js';
import type { Role, SenderAccountAdmin } from '../../shared/types.js';

async function adminViews(rows: SenderRow[], viewer: UserRow): Promise<SenderAccountAdmin[]> {
  const ids = rows.map(r => r.id);
  const usage = await usageToday(ids);
  const grants = new Map<string, string[]>();
  if (ids.length) {
    const g = await db.select().from(schema.userSenderAccess).where(inArray(schema.userSenderAccess.senderAccountId, ids));
    for (const x of g) grants.set(x.senderAccountId, [...(grants.get(x.senderAccountId) ?? []), x.userId]);
  }
  const creatorIds = [...new Set(rows.map(r => r.createdBy).filter((x): x is string => !!x))];
  const creators = new Map<string, { name: string; role: Role }>();
  if (creatorIds.length) {
    const us = await db.select({ id: schema.users.id, name: schema.users.name, role: schema.users.role })
      .from(schema.users).where(inArray(schema.users.id, creatorIds));
    for (const u of us) creators.set(u.id, { name: u.name, role: u.role });
  }
  return rows.map(r => toSenderAccountAdmin(
    r, usage.get(r.id) ?? 0, grants.get(r.id) ?? [], viewer, r.createdBy ? creators.get(r.createdBy) ?? null : null,
  ));
}

const adminView = async (row: SenderRow, viewer: UserRow) => (await adminViews([row], viewer))[0];

const r = new Hono<AppEnv>();

r.get('/', async (c) => {
  const rows = await db.select().from(schema.senderAccounts).orderBy(asc(schema.senderAccounts.displayName));
  return c.json<{ senders: SenderAccountAdmin[] }>({ senders: await adminViews(rows, me(c)) });
});

r.post('/test-credentials', async (c) => {
  const { email, appPassword } = await body(c, TestCredentialsSchema);
  const result = await testCredentials(email, appPassword);
  return c.json(result.ok ? { ok: true } : { ok: false, error: result.error });
});

r.post('/', async (c) => {
  const actor = me(c);
  const input = await body(c, CreateSenderSchema);
  const row = await createSender(c, actor, input, 'This sender account has already been added.');
  return c.json<{ sender: SenderAccountAdmin }>({ sender: await adminView(row, actor) }, 201);
});

r.patch('/:id', async (c) => {
  const row = await loadSender(c.req.param('id'));
  const input = await body(c, UpdateSenderSchema);
  const updated = await updateSender(c, row, input, { allowDisable: true });
  return c.json<{ sender: SenderAccountAdmin }>({ sender: await adminView(updated, me(c)) });
});

r.post('/:id/verify', async (c) => {
  const { result, row } = await verifySender(c, await loadSender(c.req.param('id')));
  const sender = await adminView(row, me(c));
  return c.json<{ ok: boolean; error?: string; sender: SenderAccountAdmin }>(
    result.ok ? { ok: true, sender } : { ok: false, error: result.error, sender },
  );
});

export default r;
