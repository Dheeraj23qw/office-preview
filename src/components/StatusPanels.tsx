import type { DocumentError } from '../core/errors.ts';
import { IconAlert } from './Icons.tsx';

export function ErrorPanel({ error, onRetry }: { error: DocumentError; onRetry: () => void }) {
  return (
    <div className="status-panel error" role="alert" data-testid="error-panel" data-error-code={error.code}>
      <div className="status-icon">
        <IconAlert size={28} />
      </div>
      <h3>{error.title}</h3>
      {/* Messages and details are rendered as text, never as HTML. */}
      <p>{error.message}</p>
      {error.detail && (
        <details>
          <summary>Technical details</summary>
          <code>{error.detail}</code>
        </details>
      )}
      <button type="button" className="primary-btn" onClick={onRetry} data-testid="try-another">
        Try another file
      </button>
    </div>
  );
}

export function ProgressPanel({ fileName, stage, fraction }: { fileName: string; stage: string; fraction: number | null }) {
  return (
    <div className="status-panel" role="status" aria-live="polite" data-testid="progress-panel">
      <div className="spinner large" />
      <h3>{stage}</h3>
      <p className="muted">{fileName}</p>
      <div className="progress" aria-hidden={fraction === null}>
        <div className={`progress-bar${fraction === null ? ' indeterminate' : ''}`} style={fraction === null ? undefined : { width: `${Math.round(fraction * 100)}%` }} />
      </div>
    </div>
  );
}
