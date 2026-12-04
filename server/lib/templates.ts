// Pure template helpers: the access rule, request validation and import naming.
// No database or Node imports here, so unit tests can load this file without a DB.
import { z } from 'zod';
import type { Role, ThemeId } from '../../shared/types.js';

export const THEME_IDS = ['heritage', 'meridian', 'letterhead', 'slate', 'plain'] as const satisfies readonly ThemeId[];
export const MAX_NAME = 120;
export const MAX_HTML_BYTES = 500 * 1024;
export const MAX_IMPORT = 100;

// ------------------------------------------------------------------ access rule

export interface TemplateAccess {
  /** Listed and openable. Every signed-in user sees every template. */
  view: boolean;
  /** May PUT the content: the creator only (admins included, for their own). */
  edit: boolean;
  /** May DELETE: the creator or an administrator. */
  delete: boolean;
}

/**
 * The single source of truth for who may do what with a template.
 * Templates are visible to everyone, whoever created them, so anyone can use or duplicate them.
 * Only the creator edits a template, so nobody changes a template someone else relies on;
 * administrators can also delete any template.
 */
export function templateAccess(t: { ownerId: string }, viewer: { id: string; role: Role }): TemplateAccess {
  const owner = t.ownerId === viewer.id;
  return { view: true, edit: owner, delete: owner || viewer.role === 'admin' };
}

// ------------------------------------------------------------------ validation

const byteLength = (s: string) => new TextEncoder().encode(s).length;
const GUID = z.guid({ error: 'Not a valid id.' });

export const saveTemplateSchema = z.object({
  name: z.string({ error: 'Give the template a name.' }).trim()
    .min(1, 'Give the template a name.')
    .max(MAX_NAME, `Template names can be at most ${MAX_NAME} characters.`),
  category: z.string().trim().max(60, 'Categories can be at most 60 characters.').nullable().optional()
    .transform(v => (v ? v : null)),
  subject: z.string({ error: 'Subject must be text.' }).max(998, 'The subject line is too long (max 998 characters).'),
  preheader: z.string().max(500, 'The preheader is too long (max 500 characters).').optional().default(''),
  editorMode: z.enum(['rich', 'html'], { error: "Editor mode must be 'rich' or 'html'." }),
  docJson: z.unknown().optional().transform(v => (v === undefined ? null : v)),
  html: z.string({ error: 'The template body (html) must be text.' })
    .refine(s => byteLength(s) <= MAX_HTML_BYTES, 'The template body is larger than 500 KB. Remove embedded images or unused markup.'),
  text: z.string().max(200_000, 'The plain-text part is too long.').nullable().optional().transform(v => v ?? null),
  theme: z.enum(THEME_IDS, { error: `Theme must be one of: ${THEME_IDS.join(', ')}.` }),
  includeSignature: z.boolean().optional().default(true),
  defaultSenderAccountId: GUID.nullable().optional().transform(v => v ?? null),
}).refine(v => v.docJson === null || byteLength(JSON.stringify(v.docJson) ?? '') <= 2 * MAX_HTML_BYTES, {
  message: 'The editor document is too large.', path: ['docJson'],
});

export type ValidSaveTemplate = z.output<typeof saveTemplateSchema>;

export const importSchema = z.object({
  templates: z.array(z.unknown(), { error: 'Expected { templates: [...] }.' })
    .min(1, 'There are no templates to import.')
    .max(MAX_IMPORT, `Import at most ${MAX_IMPORT} templates at a time.`),
});

/** Validate one template from an import batch; error messages name the template. */
export function parseImportItem(raw: unknown, index: number):
  { ok: true; value: ValidSaveTemplate } | { ok: false; error: string } {
  const r = saveTemplateSchema.safeParse(raw);
  if (r.success) return { ok: true, value: r.data };
  const name = raw && typeof raw === 'object' && typeof (raw as { name?: unknown }).name === 'string'
    ? ` ("${(raw as { name: string }).name.slice(0, 60)}")` : '';
  return { ok: false, error: `Template ${index + 1}${name}: ${r.error.issues[0]?.message || 'invalid.'}` };
}

// ------------------------------------------------------------------ naming

const norm = (s: string) => s.trim().toLowerCase();
const clip = (base: string, suffix: string) => base.slice(0, Math.max(1, MAX_NAME - suffix.length)).trimEnd() + suffix;

/** "<name> (copy)", trimmed to fit the 120-character limit. */
export function copyName(name: string): string {
  return clip(name, ' (copy)');
}

/**
 * Names for an import batch. A name already used by the same owner (or earlier
 * in the batch) gets " (imported)", then " (imported 2)", " (imported 3)", ...
 * Comparison is case-insensitive.
 */
export function resolveImportNames(existing: Iterable<string>, incoming: string[]): string[] {
  const taken = new Set([...existing].map(norm));
  return incoming.map((raw) => {
    const name = raw.trim();
    let candidate = name;
    for (let n = 1; taken.has(norm(candidate)); n++) {
      candidate = clip(name, n === 1 ? ' (imported)' : ` (imported ${n})`);
    }
    taken.add(norm(candidate));
    return candidate;
  });
}
