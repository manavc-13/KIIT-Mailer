// Vercel function entry. scripts/build-vercel.mjs bundles this file (and everything it
// imports) into one plain-JavaScript ESM file at .vercel/output/functions/api.func/index.mjs,
// so production never depends on Vercel compiling TypeScript or resolving our imports.
import type { IncomingMessage, ServerResponse } from 'node:http';
import { getRequestListener } from '@hono/node-server';
import { handleRequest } from './app.js';

const listener = getRequestListener(handleRequest);

/**
 * Vercel sends this deployment's OIDC identity token with every request (header
 * x-vercel-oidc-token). Blob stores connected without a read-write token authenticate with it.
 * @vercel/blob looks for it in Vercel's request context first and VERCEL_OIDC_TOKEN second;
 * copying the header into the env keeps that working regardless of how the function is launched.
 * The token identifies the project/environment (not a user) and is the same for every request.
 */
export default function handler(req: IncomingMessage, res: ServerResponse) {
  const oidc = req.headers['x-vercel-oidc-token'];
  if (typeof oidc === 'string' && oidc) process.env.VERCEL_OIDC_TOKEN = oidc;
  return listener(req, res);
}
