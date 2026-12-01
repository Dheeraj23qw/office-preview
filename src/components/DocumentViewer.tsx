import { Suspense, useCallback, useEffect, useRef, useState } from 'react';
import { LIMITS } from '../config.ts';
import { formatBytes } from '../core/detect.ts';
import { DocumentError, toDocumentError } from '../core/errors.ts';
import type { RenderStats, ValidatedDocument } from '../core/types.ts';
import { VIEWERS } from '../viewers/registry.ts';
import { ViewerErrorBoundary } from './ErrorBoundary.tsx';
import { ErrorPanel } from './StatusPanels.tsx';
import { FileBadge, IconClose, IconShield } from './Icons.tsx';

declare global {
  interface Window {
    /** Exposed for automated performance tests only. */
    __previewMetrics?: { file: string; kind: string; validationMs: number; renderMs: number; summary: string; status: 'ready' | 'error'; error?: string };
  }
}

/**
 * Reusable viewer for an already-validated document: picks the format viewer, shows the
 * loading overlay, enforces a render timeout and converts any failure into a friendly
 * error panel.
 */
export function DocumentViewer({ doc, onClose }: { doc: ValidatedDocument; onClose: () => void }) {
  const [status, setStatus] = useState<'rendering' | 'ready' | 'error'>('rendering');
  const [stats, setStats] = useState<RenderStats | null>(null);
  const [error, setError] = useState<DocumentError | null>(null);
  const settled = useRef(false);
  const entry = VIEWERS[doc.kind];
  const Viewer = entry.component;

  const onReady = useCallback(
    (s: RenderStats) => {
      if (settled.current) return;
      settled.current = true;
      setStats(s);
      setStatus('ready');
      window.__previewMetrics = { file: doc.file.name, kind: doc.kind, validationMs: doc.validationMs, renderMs: s.renderMs, summary: s.summary, status: 'ready' };
    },
    [doc],
  );
  const onError = useCallback(
    (err: unknown) => {
      const e = toDocumentError(err);
      settled.current = true;
      setError(e);
      setStatus('error');
      window.__previewMetrics = { file: doc.file.name, kind: doc.kind, validationMs: doc.validationMs, renderMs: -1, summary: '', status: 'error', error: e.message };
    },
    [doc],
  );

  useEffect(() => {
    settled.current = false;
    const timer = window.setTimeout(() => {
      if (!settled.current) onError(new DocumentError('RENDER_TIMEOUT', `The document did not finish rendering within ${LIMITS.renderTimeoutMs / 1000} seconds. It may be too large or complex for in-browser preview.`));
    }, LIMITS.renderTimeoutMs);
    return () => window.clearTimeout(timer);
  }, [doc, onError]);

  return (
    <div className="doc-viewer" data-testid="document-viewer" data-status={status}>
      <header className="doc-header">
        <FileBadge kind={doc.kind} />
        <div className="doc-title">
          <h2 title={doc.file.name}>{doc.file.name}</h2>
          <p>
            {entry.label} · {formatBytes(doc.file.size)}
            {stats && (
              <>
                {' · '}
                <span data-testid="render-summary">{stats.summary}</span> · rendered in <span data-testid="render-time">{Math.round(stats.renderMs)} ms</span>
              </>
            )}
          </p>
        </div>
        <div className="doc-chips">
          <span className="chip safe" title="Parsed and rendered locally. The file is not uploaded anywhere.">
            <IconShield size={13} /> Local only
          </span>
          {doc.warnings.map((w) => (
            <span key={w.code} className={`chip ${w.code === 'MIME_UNUSUAL' ? 'info' : 'warn'}`} title={w.message} data-testid={`warning-${w.code}`}>
              {w.code === 'MACROS_PRESENT' ? 'Macros ignored' : w.code === 'ACTIVEX_PRESENT' ? 'ActiveX ignored' : w.code === 'EMBEDDED_OBJECTS' ? 'Embedded objects' : 'Generic MIME'}
            </span>
          ))}
        </div>
        <button type="button" className="close-btn" onClick={onClose} aria-label="Close document" data-testid="close-doc">
          <IconClose />
        </button>
      </header>

      <div className="doc-content">
        {status === 'error' && error ? (
          <ErrorPanel error={error} onRetry={onClose} />
        ) : (
          <ViewerErrorBoundary onError={onError}>
            <Suspense fallback={null}>
              <Viewer doc={doc} onReady={onReady} onError={onError} />
            </Suspense>
          </ViewerErrorBoundary>
        )}
        {status === 'rendering' && (
          <div className="render-overlay" data-testid="rendering">
            <div className="spinner" />
            <p>Rendering {entry.label.toLowerCase()}…</p>
            <small>Engine: {entry.engine}</small>
          </div>
        )}
      </div>
      {stats?.notes?.length ? (
        <footer className="doc-footer">
          {stats.notes.map((n) => (
            <span key={n}>{n}</span>
          ))}
        </footer>
      ) : null}
    </div>
  );
}
