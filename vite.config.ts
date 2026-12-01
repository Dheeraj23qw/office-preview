import react from '@vitejs/plugin-react';
import { defineConfig, type Plugin } from 'vite';

/**
 * Content-Security-Policy for the production build (dev is excluded because React Fast
 * Refresh injects an inline script). Documents are untrusted: nothing rendered from them
 * may load remote resources, run script or open frames.
 * - style-src needs 'unsafe-inline': docx-preview emits <style> blocks and inline styles.
 * - blob:/data: are required for images, fonts and media extracted from the documents.
 * Set the same policy (plus frame-ancestors) as an HTTP header when deploying.
 */
const CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' blob: data:",
  "font-src 'self' blob: data:",
  "media-src 'self' blob:",
  "worker-src 'self' blob:",
  "connect-src 'self' blob: data:",
  "object-src 'none'",
  "frame-src 'none'",
  "base-uri 'none'",
  "form-action 'none'",
].join('; ');

function cspPlugin(): Plugin {
  return {
    name: 'inject-csp',
    apply: 'build',
    transformIndexHtml: (html) => html.replace('<head>', `<head>\n    <meta http-equiv="Content-Security-Policy" content="${CSP}" />`),
  };
}

export default defineConfig({
  plugins: [react(), cspPlugin()],
  worker: { format: 'es' },
  optimizeDeps: {
    include: ['docx-preview', '@aiden0z/pptx-renderer', 'fflate', 'numfmt'],
  },
  build: {
    target: 'es2022',
    chunkSizeWarningLimit: 2500, // the PPTX engine (with ECharts) is large but lazy-loaded
  },
  server: { port: 5173, strictPort: true },
  preview: { port: 4173, strictPort: true },
});
