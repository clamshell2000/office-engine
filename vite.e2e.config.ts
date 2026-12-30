import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

/** fixture app for the browser tests (e2e/): samples come from the playground */
export default defineConfig({
  root: 'e2e/app',
  publicDir: '../../playground/public',
  plugins: [react()],
  // (a version of its own, so that the tests read the same About on every checkout)
  define: { __OE_VERSION__: JSON.stringify('9.8.7') },
  logLevel: 'error',
  // (a folder of its own for the packages made ready for the browser. The playground's server, and that of another checkout
  // with the same `node_modules`, make them anew in the common one, under a browser that is loading them: the document did
  // not load, or it ran with two copies of react-dom, where `flushSync` of the one draws nothing of the other. All of them
  // are named, so that none is found late and the page loaded again in the middle of a test.)
  cacheDir: fileURLToPath(new URL('.vite/e2e', import.meta.url)),
  optimizeDeps: { include: ['pdfjs-dist', 'react', 'react-dom', 'react-dom/client', 'react/jsx-dev-runtime', 'react/jsx-runtime'] },
  worker: { format: 'es' },
})
