import { defineConfig } from 'vite';

// Builds the Streamlit custom component (apps/streamlit/frontend) into a static bundle that
// Streamlit serves from apps/streamlit/docrender_component/build. base './' because Streamlit
// serves components under /component/<name>/.
export default defineConfig({
  root: 'apps/streamlit/frontend',
  base: './',
  worker: { format: 'es' },
  build: { outDir: '../docrender_component/build', emptyOutDir: true, target: 'es2022', chunkSizeWarningLimit: 4000 },
});
