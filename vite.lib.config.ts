import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// Library build: ES modules, one chunk per adapter (adapters are dynamically imported, so a
// consumer only downloads the engines for formats it actually opens). Engines stay external
// so the consumer's bundler dedupes them.
export default defineConfig({
  plugins: [react()],
  worker: { format: 'es' },
  build: {
    target: 'es2022',
    outDir: 'dist',
    emptyOutDir: true,
    // llm/index: compact text for LLM prompts; no DOM, no CSS, runs in Node and browsers.
    lib: { entry: { index: 'src/index.ts', 'react/index': 'src/react/index.tsx', 'llm/index': 'src/llm/index.ts' }, formats: ['es'], cssFileName: 'docrender' },
    rollupOptions: {
      external: [/^react($|\/)/, /^react-dom($|\/)/, 'pdfjs-dist', /^pdfjs-dist\/(?!.*\?url$)/, 'docx-preview', '@e965/xlsx', 'markdown-it', 'dompurify', 'papaparse', 'yaml', 'fflate'],
    },
  },
});
