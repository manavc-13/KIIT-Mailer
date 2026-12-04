import { describe, expect, it } from 'vitest';
import {
  copyName, MAX_HTML_BYTES, parseImportItem, resolveImportNames, saveTemplateSchema, templateAccess,
} from '../server/lib/templates';

const owner = { id: 'owner', role: 'sender' as const };
const other = { id: 'other', role: 'sender' as const };
const admin = { id: 'admin', role: 'admin' as const };
const tpl = { ownerId: 'owner' };

describe('templateAccess (everyone sees every template)', () => {
  it('every user can see every template', () => {
    expect(templateAccess(tpl, owner).view).toBe(true);
    expect(templateAccess(tpl, other).view).toBe(true);
    expect(templateAccess(tpl, admin).view).toBe(true);
  });

  it('only the creator edits; the creator or an admin deletes', () => {
    expect(templateAccess(tpl, owner)).toEqual({ view: true, edit: true, delete: true });
    expect(templateAccess(tpl, other)).toEqual({ view: true, edit: false, delete: false });
    expect(templateAccess(tpl, admin)).toEqual({ view: true, edit: false, delete: true });
    expect(templateAccess({ ownerId: 'admin' }, admin)).toEqual({ view: true, edit: true, delete: true });
  });
});

describe('import naming', () => {
  it('suffixes names that clash with the owner\'s templates or earlier imports (case-insensitive)', () => {
    expect(resolveImportNames(['Circular', 'notice'], ['Circular', 'Notice', 'New', 'new', 'Circular']))
      .toEqual(['Circular (imported)', 'Notice (imported)', 'New', 'new (imported)', 'Circular (imported 2)']);
  });
  it('keeps names within 120 characters', () => {
    const long = 'x'.repeat(120);
    const [n] = resolveImportNames([long], [long]);
    expect(n.length).toBeLessThanOrEqual(120);
    expect(n.endsWith(' (imported)')).toBe(true);
    expect(copyName(long)).toHaveLength(120);
    expect(copyName('Invite')).toBe('Invite (copy)');
  });
});

describe('save validation', () => {
  const ok = { name: ' Invite ', subject: 'Hi', editorMode: 'rich', html: '<p>x</p>', theme: 'heritage' };
  it('accepts a minimal template and fills defaults', () => {
    const r = saveTemplateSchema.parse(ok);
    expect(r).toMatchObject({ name: 'Invite', category: null, preheader: '', docJson: null, text: null, includeSignature: true, defaultSenderAccountId: null });
  });
  it('rejects bad names, themes, oversize html and bad sender ids with readable messages', () => {
    const msg = (v: unknown) => { const r = saveTemplateSchema.safeParse(v); return r.success ? null : r.error.issues[0].message; };
    expect(msg({ ...ok, name: '   ' })).toMatch(/name/i);
    expect(msg({ ...ok, name: 'x'.repeat(121) })).toMatch(/120/);
    expect(msg({ ...ok, theme: 'neon' })).toMatch(/Theme must be one of/);
    expect(msg({ ...ok, html: 'x'.repeat(MAX_HTML_BYTES + 1) })).toMatch(/500 KB/);
    expect(msg({ ...ok, html: 'x'.repeat(MAX_HTML_BYTES) })).toBeNull();
    expect(msg({ ...ok, defaultSenderAccountId: 'nope' })).toMatch(/valid id/);
  });
  it('names the failing template in import errors', () => {
    const r = parseImportItem({ ...ok, name: 'Bad', theme: 'neon' }, 2);
    expect(r).toEqual({ ok: false, error: expect.stringMatching(/^Template 3 \("Bad"\): Theme/) });
  });
});
