// /api/senders: sender accounts for the signed-in user.
//
//   GET  /            accounts the user can send from right now (enabled; own + allotted; admins: all)
//   GET  /manage      accounts for the "Sender accounts" page (own + allotted, including disabled)
//   POST /            add an account the user owns (Gmail sign-in must succeed first)
//   PATCH /:id        edit an account the user added (admins: any). Enable/disable is admin-only.
//   POST /:id/verify  re-test the stored App Password of an account the user added
//   POST /test-credentials  check an email + App Password without saving anything
import { Hono } from 'hono';
import { body, forbidden, notFound } from '../lib/http.js';
import { me, requireUser } from '../lib/session.js';
import { canManageSender, visibleSenderRows, type SenderRow } from '../lib/access.js';
import { toManagedSender, toSenderAccount, usageToday } from '../lib/senders.js';
import {
  CreateSenderSchema, TestCredentialsSchema, UpdateSenderSchema,
  createSender, loadSender, testCredentials, updateSender, verifySender,
} from '../lib/sender-management.js';
import type { AppEnv, UserRow } from '../types.js';
import type { ManagedSenderAccount, SenderAccount } from '../../shared/types.js';

const byName = (a: SenderRow, b: SenderRow) => a.displayName.localeCompare(b.displayName);

async function managedView(row: SenderRow, user: UserRow): Promise<ManagedSenderAccount> {
  const usage = await usageToday([row.id]);
  return toManagedSender(row, usage.get(row.id) ?? 0, user);
}

/** Loads an account the user may edit; 404 (not 403) when they can't even see it. */
async function loadManageable(user: UserRow, id: string): Promise<SenderRow> {
  const row = await loadSender(id);
  if (canManageSender(user, row)) return row;
  const visible = await visibleSenderRows(user, { enabledOnly: false });
  if (visible.some(v => v.id === row.id)) {
    throw forbidden('This account was allotted to you by an administrator. Only an administrator can change it.');
  }
  throw notFound('Sender account not found.');
}

const r = new Hono<AppEnv>();
r.use('*', requireUser);

r.get('/', async (c) => {
  const user = me(c);
  const rows = (await visibleSenderRows(user, { enabledOnly: true })).sort(byName);
  const usage = await usageToday(rows.map(s => s.id));
  return c.json<{ senders: SenderAccount[] }>({ senders: rows.map(s => toSenderAccount(s, usage.get(s.id) ?? 0, user)) });
});

r.get('/manage', async (c) => {
  const user = me(c);
  const rows = (await visibleSenderRows(user, { enabledOnly: false })).sort(byName);
  const usage = await usageToday(rows.map(s => s.id));
  return c.json<{ senders: ManagedSenderAccount[] }>({ senders: rows.map(s => toManagedSender(s, usage.get(s.id) ?? 0, user)) });
});

r.post('/test-credentials', async (c) => {
  const { email, appPassword } = await body(c, TestCredentialsSchema);
  const result = await testCredentials(email, appPassword);
  return c.json(result.ok ? { ok: true } : { ok: false, error: result.error });
});

r.post('/', async (c) => {
  const user = me(c);
  const input = await body(c, CreateSenderSchema);
  const row = await createSender(c, user, input,
    'This mailbox has already been added to KIIT Mailer. Ask the administrator to allot it to you.');
  return c.json<{ sender: ManagedSenderAccount }>({ sender: await managedView(row, user) }, 201);
});

r.patch('/:id', async (c) => {
  const user = me(c);
  const row = await loadManageable(user, c.req.param('id'));
  const input = await body(c, UpdateSenderSchema);
  const updated = await updateSender(c, row, input, { allowDisable: user.role === 'admin' });
  return c.json<{ sender: ManagedSenderAccount }>({ sender: await managedView(updated, user) });
});

r.post('/:id/verify', async (c) => {
  const user = me(c);
  const { result, row } = await verifySender(c, await loadManageable(user, c.req.param('id')));
  const sender = await managedView(row, user);
  return c.json<{ ok: boolean; error?: string; sender: ManagedSenderAccount }>(
    result.ok ? { ok: true, sender } : { ok: false, error: result.error, sender },
  );
});

export default r;
