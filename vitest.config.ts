import { defineConfig } from 'vitest/config';
import path from 'node:path';

export default defineConfig({
  resolve: { alias: { '@': path.resolve(import.meta.dirname, 'src') } },
  test: {
    include: ['tests/**/*.test.ts', 'tests/**/*.test.tsx'],
    environment: 'node',
    // The UI tests mount whole pages (including the TipTap editor) in jsdom. On a busy machine
    // that can exceed vitest's 5 s default, and one timed-out test leaves a half-mounted page
    // that breaks the next ones. 20 s is generous for real hangs and never hit normally.
    testTimeout: 20_000,
  },
});
