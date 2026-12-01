// TanStack Query hooks for the admin screens.
import { keepPreviousData, useQuery } from '@tanstack/react-query';
import { api } from '@/lib/api';
import type { AdminUser, ManagedSenderAccount, SenderAccountAdmin } from '../../shared/types';

export const ADMIN_USERS_KEY = ['admin', 'users'] as const;
export const ADMIN_SENDERS_KEY = ['admin', 'senders'] as const;
/** Self-service list (own + allotted). Under the ['senders'] prefix, so sender mutations refresh it too. */
export const MANAGED_SENDERS_KEY = ['senders', 'manage'] as const;
export const SUPPRESSIONS_KEY = ['admin', 'suppressions'] as const;
/** The server returns at most this many suppressions per request (newest first). */
export const SUPPRESSIONS_LIST_MAX = 5000;

export interface Suppression { email: string; reason: 'unsubscribed' | 'bounced' | 'manual'; note: string | null; at: string }

export function useAdminUsers(opts: { enabled?: boolean } = {}) {
  return useQuery({
    queryKey: ADMIN_USERS_KEY,
    enabled: opts.enabled ?? true,
    queryFn: async () => (await api.get<{ users: AdminUser[] }>('/admin/users')).users,
  });
}

export function useAdminSenders(opts: { enabled?: boolean } = {}) {
  return useQuery({
    queryKey: ADMIN_SENDERS_KEY,
    enabled: opts.enabled ?? true,
    queryFn: async () => (await api.get<{ senders: SenderAccountAdmin[] }>('/admin/senders')).senders,
  });
}

/** Accounts the signed-in user added or was allotted (any role), for the self-service page. */
export function useManagedSenders(opts: { enabled?: boolean } = {}) {
  return useQuery({
    queryKey: MANAGED_SENDERS_KEY,
    enabled: opts.enabled ?? true,
    queryFn: async () => (await api.get<{ senders: ManagedSenderAccount[] }>('/senders/manage')).senders,
  });
}

/** Suppressions, newest first. `q` searches addresses on the server (needed beyond the 5,000 cap). */
export function useSuppressions(q = '', opts: { enabled?: boolean } = {}) {
  const term = q.trim().toLowerCase();
  return useQuery({
    queryKey: [...SUPPRESSIONS_KEY, term],
    queryFn: async ({ signal }) => (await api.get<{ suppressions: Suppression[] }>(
      term ? `/admin/suppressions?q=${encodeURIComponent(term)}` : '/admin/suppressions', { signal },
    )).suppressions,
    enabled: opts.enabled ?? true,
    placeholderData: term ? keepPreviousData : undefined,
  });
}
