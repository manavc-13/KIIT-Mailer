// Which Vercel Blob stores are connected to this deployment, and how to authenticate to them.
//
// Vercel connects a Blob store to a project in one of two ways:
//   1. Read-write token: an env var such as BLOB_READ_WRITE_TOKEN ("vercel_blob_rw_<storeId>_...").
//   2. Token-less (newer, the default for private stores): only the store id is set, under the
//      prefix chosen when the store was connected, e.g. BLOB_READ_WRITE_TOKEN_STORE_ID or
//      BLOB_STORE_ID, plus <PREFIX>_WEBHOOK_PUBLIC_KEY. The function then authenticates with the
//      Vercel OIDC token that Vercel sends with every request (see server/vercel.ts).
//
// The private store holds attachments (and images when there is no public store). An optional
// public store holds in-body images so mail clients can load them directly.

export type BlobAuth = { token: string } | { storeId: string };
export interface BlobStoreCreds {
  /** Spread into @vercel/blob calls: put/get/head/del/issueSignedToken. */
  auth: BlobAuth;
  /** Lower-case store id as it appears in blob URLs (<id>.private.blob.vercel-storage.com). */
  urlId: string | null;
  mode: 'token' | 'oidc';
  /** Verifies Vercel's upload-completed callback in the token-less flow. */
  webhookPublicKey: string | null;
}

const env = (name: string) => (process.env[name] || '').trim();

/** Store id embedded in a read-write token ("vercel_blob_rw_<storeId>_<secret>"). */
export function storeIdFromToken(token: string): string | null {
  const m = /^vercel_blob_rw_([A-Za-z0-9]+)_/.exec(token || '');
  return m ? m[1].toLowerCase() : null;
}

/** "store_AbC123" -> "abc123" (the form used in blob URLs). */
export const normalizeStoreId = (id: string) => id.replace(/^store_/i, '').toLowerCase();

/**
 * Token-less store ids, by prefix. Explicit names first; then any other `<PREFIX>_STORE_ID`
 * whose value looks like a store id, so a custom prefix chosen in the Vercel UI still works.
 */
function findStoreId(wantPublic: boolean): { id: string; prefix: string } | null {
  const explicit = wantPublic
    ? ['BLOB_PUBLIC_STORE_ID', 'BLOB_PUBLIC_READ_WRITE_TOKEN_STORE_ID']
    : ['BLOB_STORE_ID', 'BLOB_READ_WRITE_TOKEN_STORE_ID', 'BLOB_PRIVATE_STORE_ID'];
  for (const name of explicit) {
    if (env(name)) return { id: env(name), prefix: name.replace(/_STORE_ID$/, '') };
  }
  for (const [name, value] of Object.entries(process.env)) {
    if (!value || !/_STORE_ID$/.test(name) || !/^store_[A-Za-z0-9]+$/.test(value.trim())) continue;
    if (/PUBLIC/i.test(name) !== wantPublic) continue;
    if (/^(BLOB_STORE_ID|BLOB_READ_WRITE_TOKEN_STORE_ID|BLOB_PRIVATE_STORE_ID|BLOB_PUBLIC_STORE_ID|BLOB_PUBLIC_READ_WRITE_TOKEN_STORE_ID)$/.test(name)) continue;
    return { id: value.trim(), prefix: name.replace(/_STORE_ID$/, '') };
  }
  return null;
}

function resolve(wantPublic: boolean): BlobStoreCreds | null {
  const token = env(wantPublic ? 'BLOB_PUBLIC_READ_WRITE_TOKEN' : 'BLOB_READ_WRITE_TOKEN');
  if (token) return { auth: { token }, urlId: storeIdFromToken(token), mode: 'token', webhookPublicKey: null };
  const found = findStoreId(wantPublic);
  if (!found) return null;
  const webhookPublicKey = env(`${found.prefix}_WEBHOOK_PUBLIC_KEY`) || (wantPublic ? '' : env('BLOB_WEBHOOK_PUBLIC_KEY')) || null;
  return { auth: { storeId: found.id }, urlId: normalizeStoreId(found.id), mode: 'oidc', webhookPublicKey };
}

export const privateStore = (): BlobStoreCreds | null => resolve(false);
export const publicStore = (): BlobStoreCreds | null => resolve(true);

/** Which connected store a blob URL belongs to (null = not ours, or not a blob URL). */
export function storeOfUrl(url: string): 'private' | 'public' | null {
  let host: string;
  try {
    const u = new URL(url);
    if (u.protocol !== 'https:') return null;
    host = u.hostname.toLowerCase();
  } catch { return null; }
  if (!host.endsWith('.blob.vercel-storage.com')) return null;
  const matches = (s: BlobStoreCreds | null) => !!s && (s.urlId ? host.startsWith(s.urlId + '.') : true);
  const pub = publicStore(); const priv = privateStore();
  if (matches(pub) && (host.includes('.public.') || !matches(priv))) return 'public';
  if (matches(priv)) return 'private';
  return null;
}
