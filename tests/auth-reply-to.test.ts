// Sender accounts accept several Reply-To addresses.
import { describe, expect, it, vi } from 'vitest';
import { MAX_REPLY_TO, parseReplyTo } from '../shared/text';

// sender-management.ts imports the DB client at load; the schemas don't touch it.
vi.mock('../server/db/client.js', () => ({ db: {}, schema: {} }));
const { CreateSenderSchema, UpdateSenderSchema } = await import('../server/lib/sender-management.js');

describe('parseReplyTo', () => {
  it('accepts commas, semicolons, spaces and new lines; lower-cases and de-duplicates', () => {
    expect(parseReplyTo('Office@KIIT.ac.in; dean@kiit.ac.in\nregistrar@kiit.ac.in  office@kiit.ac.in')).toEqual({
      value: 'office@kiit.ac.in, dean@kiit.ac.in, registrar@kiit.ac.in',
      addresses: ['office@kiit.ac.in', 'dean@kiit.ac.in', 'registrar@kiit.ac.in'],
      invalid: [],
    });
  });

  it('is empty for blank input and reports invalid entries', () => {
    expect(parseReplyTo('  ').value).toBeNull();
    expect(parseReplyTo('office@kiit.ac.in, not-an-email').invalid).toEqual(['not-an-email']);
  });
});

describe('sender account reply-to validation', () => {
  const base = { email: 'iqac@kiit.ac.in', displayName: 'IQAC', appPassword: 'abcdabcdabcdabcd' };

  it('stores several addresses in a normalized list', () => {
    const r = CreateSenderSchema.parse({ ...base, replyTo: 'Office@kiit.ac.in;dean@kiit.ac.in' });
    expect(r.replyTo).toBe('office@kiit.ac.in, dean@kiit.ac.in');
  });

  it('still accepts a single address, and empty means none', () => {
    expect(UpdateSenderSchema.parse({ replyTo: 'office@kiit.ac.in' }).replyTo).toBe('office@kiit.ac.in');
    expect(UpdateSenderSchema.parse({ replyTo: '' }).replyTo).toBeNull();
    expect(UpdateSenderSchema.parse({ replyTo: null }).replyTo).toBeNull();
  });

  it('rejects an invalid address with a clear message', () => {
    const r = UpdateSenderSchema.safeParse({ replyTo: 'office@kiit.ac.in, nope' });
    expect(r.success).toBe(false);
    expect(r.error?.issues[0].message).toMatch(/Not a valid reply-to address: nope/);
  });

  it(`allows at most ${MAX_REPLY_TO} addresses`, () => {
    const many = Array.from({ length: MAX_REPLY_TO + 1 }, (_, i) => `a${i}@kiit.ac.in`).join(', ');
    expect(UpdateSenderSchema.safeParse({ replyTo: many }).success).toBe(false);
    const ok = Array.from({ length: MAX_REPLY_TO }, (_, i) => `a${i}@kiit.ac.in`).join(', ');
    expect(UpdateSenderSchema.safeParse({ replyTo: ok }).success).toBe(true);
  });
});
