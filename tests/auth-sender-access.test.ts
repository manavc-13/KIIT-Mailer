// Who may use and who may edit a sender account (pure rules from server/lib/access.ts).
import { describe, expect, it, vi } from 'vitest';

// access.ts imports the DB client at module load; the pure helpers don't touch it.
vi.mock('../server/db/client.js', () => ({ db: {}, schema: {} }));
const { canManageSender, ownsSender } = await import('../server/lib/access.js');

const admin = { id: 'a1', role: 'admin' as const };
const ravi = { id: 'u2', role: 'sender' as const };
const meena = { id: 'u3', role: 'sender' as const };

describe('sender account ownership', () => {
  it('the user who added an account owns it', () => {
    expect(ownsSender(ravi, { createdBy: 'u2' })).toBe(true);
    expect(ownsSender(meena, { createdBy: 'u2' })).toBe(false);
  });

  it('an account whose creator was removed has no owner', () => {
    expect(ownsSender(ravi, { createdBy: null })).toBe(false);
  });

  it('admins can manage every account; senders only the ones they added', () => {
    expect(canManageSender(admin, { createdBy: 'u2' })).toBe(true);
    expect(canManageSender(admin, { createdBy: null })).toBe(true);
    expect(canManageSender(ravi, { createdBy: 'u2' })).toBe(true);
    expect(canManageSender(meena, { createdBy: 'u2' })).toBe(false);
    expect(canManageSender(ravi, { createdBy: 'a1' })).toBe(false); // added by an admin and allotted: read-only
  });
});
