import { defineConfig } from 'vite';
import { fileURLToPath } from 'node:url';

// Serves this folder, with the fixture corpus at the site root for "Load samples".
// It imports the built library from ../../dist, so run `npm run build` in docrender first.
export default defineConfig({
  root: fileURLToPath(new URL('.', import.meta.url)),
  publicDir: fileURLToPath(new URL('../../fixtures', import.meta.url)),
  server: { port: 5290, strictPort: true, fs: { allow: ['../..'] } },
  worker: { format: 'es' },
});
