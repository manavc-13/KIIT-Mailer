// Blob store detection: classic read-write tokens and Vercel's token-less (OIDC) connection.
import { afterEach, describe, expect, it } from 'vitest';
import { privateStore, publicStore, storeOfUrl, normalizeStoreId } from '../server/lib/blob-stores.js';

const KEYS = ['BLOB_READ_WRITE_TOKEN', 'BLOB_PUBLIC_READ_WRITE_TOKEN', 'BLOB_STORE_ID', 'BLOB_READ_WRITE_TOKEN_STORE_ID',
  'BLOB_READ_WRITE_TOKEN_WEBHOOK_PUBLIC_KEY', 'BLOB_PUBLIC_STORE_ID', 'KIIT_FILES_STORE_ID', 'KIIT_FILES_WEBHOOK_PUBLIC_KEY'];
const saved = Object.fromEntries(KEYS.map(k => [k, process.env[k]]));
afterEach(() => { for (const k of KEYS) { if (saved[k] === undefined) delete process.env[k]; else process.env[k] = saved[k]; } });
const clear = () => { for (const k of KEYS) delete process.env[k]; };

describe('Blob store detection', () => {
  it('reports nothing when no store is connected', () => {
    clear();
    expect(privateStore()).toBeNull();
    expect(publicStore()).toBeNull();
  });

  it('uses a read-write token when one is set', () => {
    clear();
    process.env.BLOB_READ_WRITE_TOKEN = 'vercel_blob_rw_AbC123_secret';
    const s = privateStore()!;
    expect(s.mode).toBe('token');
    expect(s.auth).toEqual({ token: 'vercel_blob_rw_AbC123_secret' });
    expect(s.urlId).toBe('abc123');
  });

  it('detects a token-less store connected with prefix BLOB_READ_WRITE_TOKEN (this project)', () => {
    clear();
    process.env.BLOB_READ_WRITE_TOKEN_STORE_ID = 'store_XyZ789';
    process.env.BLOB_READ_WRITE_TOKEN_WEBHOOK_PUBLIC_KEY = 'pk';
    const s = privateStore()!;
    expect(s.mode).toBe('oidc');
    expect(s.auth).toEqual({ storeId: 'store_XyZ789' });
    expect(s.urlId).toBe('xyz789');
    expect(s.webhookPublicKey).toBe('pk');
  });

  it('detects the default BLOB_STORE_ID and a custom prefix', () => {
    clear();
    process.env.BLOB_STORE_ID = 'store_Default1';
    expect(privateStore()!.urlId).toBe('default1');
    clear();
    process.env.KIIT_FILES_STORE_ID = 'store_Custom9';
    process.env.KIIT_FILES_WEBHOOK_PUBLIC_KEY = 'pk2';
    expect(privateStore()).toMatchObject({ mode: 'oidc', urlId: 'custom9', webhookPublicKey: 'pk2' });
  });

  it('keeps public and private stores apart', () => {
    clear();
    process.env.BLOB_READ_WRITE_TOKEN_STORE_ID = 'store_Priv1';
    process.env.BLOB_PUBLIC_STORE_ID = 'store_Pub2';
    expect(privateStore()!.urlId).toBe('priv1');
    expect(publicStore()!.urlId).toBe('pub2');
    expect(storeOfUrl('https://priv1.private.blob.vercel-storage.com/attachments/x.pdf')).toBe('private');
    expect(storeOfUrl('https://pub2.public.blob.vercel-storage.com/images/x.png')).toBe('public');
    expect(storeOfUrl('https://other.private.blob.vercel-storage.com/a')).toBeNull();
    expect(storeOfUrl('http://priv1.private.blob.vercel-storage.com/a')).toBeNull();
    expect(storeOfUrl('https://example.com/a')).toBeNull();
  });

  it('normalizes store ids to the URL form', () => {
    expect(normalizeStoreId('store_AbC')).toBe('abc');
    expect(normalizeStoreId('AbC')).toBe('abc');
  });
});
