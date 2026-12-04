// Template data access for the library page, picker and save dialog.
import { useQuery, useQueryClient, type QueryClient } from '@tanstack/react-query';
import { api } from '@/lib/api';
import type { Template, TemplateSummary, ThemeId } from '../../shared/types';
import { THEMES } from '../../shared/themes';

export { useTemplates } from '@/lib/queries';

/**
 * Full template detail. Keyed by updatedAt (outside the ['templates'] prefix) so
 * refreshing the list only refetches templates that actually changed.
 */
export const detailKey = (id: string, updatedAt?: string) => ['template-detail', id, updatedAt ?? ''] as const;

export function useTemplateDetail(summary: Pick<TemplateSummary, 'id' | 'updatedAt'> | null, enabled = true) {
  return useQuery({
    queryKey: detailKey(summary?.id ?? '', summary?.updatedAt),
    queryFn: async () => (await api.get<{ template: Template }>(`/templates/${summary!.id}`)).template,
    enabled: enabled && !!summary,
    staleTime: Infinity,
    gcTime: 10 * 60 * 1000,
  });
}

export function fetchTemplate(qc: QueryClient, summary: Pick<TemplateSummary, 'id' | 'updatedAt'>): Promise<Template> {
  return qc.fetchQuery({
    queryKey: detailKey(summary.id, summary.updatedAt),
    queryFn: async () => (await api.get<{ template: Template }>(`/templates/${summary.id}`)).template,
    staleTime: Infinity,
  });
}

/** Seed the detail cache after a save so the next open is instant. */
export function primeTemplate(qc: QueryClient, t: Template) {
  qc.setQueryData(detailKey(t.id, t.updatedAt), t);
}

export function useInvalidateTemplates() {
  const qc = useQueryClient();
  return () => qc.invalidateQueries({ queryKey: ['templates'] });
}

const FALLBACK_THEME_LABELS: Record<ThemeId, string> = {
  heritage: 'Heritage', meridian: 'Meridian', letterhead: 'Letterhead', slate: 'Slate', plain: 'Plain',
};

export function themeLabel(id: ThemeId): string {
  return THEMES.find(t => t.id === id)?.label ?? FALLBACK_THEME_LABELS[id] ?? id;
}

/** Distinct, sorted categories. */
export function categoriesOf(list: TemplateSummary[] | undefined): string[] {
  const set = new Map<string, string>();
  for (const t of list ?? []) {
    const c = t.category?.trim();
    if (c && !set.has(c.toLowerCase())) set.set(c.toLowerCase(), c);
  }
  return [...set.values()].sort((a, b) => a.localeCompare(b));
}

const rtf = new Intl.RelativeTimeFormat('en', { numeric: 'auto' });
export function relativeTime(isoDate: string, now = Date.now()): string {
  const diff = (new Date(isoDate).getTime() - now) / 1000;
  const abs = Math.abs(diff);
  if (abs < 60) return 'just now';
  if (abs < 3600) return rtf.format(Math.round(diff / 60), 'minute');
  if (abs < 86400) return rtf.format(Math.round(diff / 3600), 'hour');
  if (abs < 86400 * 7) return rtf.format(Math.round(diff / 86400), 'day');
  return new Date(isoDate).toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric' });
}
