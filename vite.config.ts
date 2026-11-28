import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { fileURLToPath } from 'node:url';

// Playground + visual-test harness. The fixture corpus (fixtures/) is served at the site root.
export default defineConfig({
  root: 'demo',
  publicDir: '../fixtures',
  plugins: [react()],
  server: { port: 5288, strictPort: true, fs: { allow: ['..'] } },
  worker: { format: 'es' },
  build: {
    outDir: '../dist-demo',
    emptyOutDir: true,
    target: 'es2022',
    rollupOptions: { input: { index: fileURLToPath(new URL('./demo/index.html', import.meta.url)), harness: fileURLToPath(new URL('./demo/harness.html', import.meta.url)) } },
  },
});
