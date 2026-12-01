import { lazy, type ComponentType, type LazyExoticComponent } from 'react';
import type { DocumentKind, ViewerProps } from '../core/types.ts';

function lazyWithRetry<T extends ComponentType<ViewerProps>>(loader: () => Promise<{ default: T }>): LazyExoticComponent<T> {
  return lazy(async () => {
    try {
      return await loader();
    } catch (err) {
      // Retry once after a brief tick in case Vite dev optimization or a transient chunk fetch raced.
      await new Promise((r) => setTimeout(r, 150));
      return loader().catch(() => {
        throw err;
      });
    }
  });
}

/**
 * One entry per format. Each viewer is code-split, so the DOCX, PPTX and XLSX engines are
 * only downloaded when a file of that type is opened, and any of them can be replaced
 * (e.g. by a server-side PDF viewer) without touching the rest of the app.
 */
export const VIEWERS: Record<DocumentKind, { label: string; engine: string; component: LazyExoticComponent<ComponentType<ViewerProps>> }> = {
  docx: { label: 'Word document', engine: 'docx-preview', component: lazyWithRetry(() => import('./docx/DocxViewer.tsx')) },
  pptx: { label: 'PowerPoint presentation', engine: '@aiden0z/pptx-renderer', component: lazyWithRetry(() => import('./pptx/PptxViewer.tsx')) },
  xlsx: { label: 'Excel workbook', engine: 'built-in worker reader (fflate + numfmt)', component: lazyWithRetry(() => import('./xlsx/XlsxViewer.tsx')) },
};
