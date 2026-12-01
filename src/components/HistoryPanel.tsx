import { useMemo, useState } from 'react';
import { formatBytes } from '../core/detect.ts';
import type { HistoryEntry } from '../core/history.ts';
import type { DocumentKind } from '../core/types.ts';
import { FileBadge, IconClose } from './Icons.tsx';

interface Props {
  entries: HistoryEntry[];
  warning?: string;
  onReopen: (entry: HistoryEntry) => void;
  onRemove: (id: string) => void;
  onClear: () => void;
}

const KIND_FILTERS: { id: 'all' | DocumentKind; label: string }[] = [
  { id: 'all', label: 'All' },
  { id: 'docx', label: 'DOCX' },
  { id: 'pptx', label: 'PPTX' },
  { id: 'xlsx', label: 'XLSX' },
];

function formatDate(ts: number): string {
  return new Date(ts).toLocaleString(undefined, {
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}

export function HistoryPanel({ entries, warning, onReopen, onRemove, onClear }: Props) {
  const [query, setQuery] = useState('');
  const [kindFilter, setKindFilter] = useState<'all' | DocumentKind>('all');

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return entries.filter((e) => {
      if (kindFilter !== 'all' && e.kind !== kindFilter) return false;
      if (q && !e.name.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [entries, query, kindFilter]);

  if (entries.length === 0 && !warning) return null;

  return (
    <section className="history-panel" aria-label="Recent documents" data-testid="history-panel">
      <div className="history-header">
        <h3>Recent documents</h3>
        {entries.length > 0 && (
          <button type="button" className="history-clear-btn" onClick={onClear} data-testid="history-clear">
            Clear history
          </button>
        )}
      </div>

      {warning && (
        <div className="history-warning" role="status" data-testid="history-warning">
          {warning}
        </div>
      )}

      {entries.length > 0 && (
        <>
          <div className="history-controls">
            <input
              type="search"
              className="history-search"
              placeholder="Search recent files…"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              aria-label="Search recent files"
              data-testid="history-search"
            />
            <div className="history-filters" role="group" aria-label="Filter by document type">
              {KIND_FILTERS.map((f) => (
                <button
                  key={f.id}
                  type="button"
                  className={`history-filter${kindFilter === f.id ? ' active' : ''}`}
                  onClick={() => setKindFilter(f.id)}
                  data-testid={`history-filter-${f.id}`}
                >
                  {f.label}
                </button>
              ))}
            </div>
          </div>

          {filtered.length === 0 ? (
            <p className="history-empty" data-testid="history-no-matches">
              No recent documents match your filter.
            </p>
          ) : (
            <ul className="history-list">
              {filtered.map((entry) => (
                <li key={entry.id} className="history-item" data-testid="history-item">
                  <FileBadge kind={entry.kind} />
                  <div className="history-meta">
                    <span className="history-name" title={entry.name}>
                      {entry.name}
                    </span>
                    <span className="history-sub">
                      {entry.kind.toUpperCase()} · {formatBytes(entry.size)} · {formatDate(entry.lastOpenedAt)}
                    </span>
                  </div>
                  <div className="history-actions">
                    {entry.hasCachedFile ? (
                      <button
                        type="button"
                        className="history-reopen-btn"
                        onClick={() => onReopen(entry)}
                        data-testid="history-reopen"
                      >
                        Reopen
                      </button>
                    ) : (
                      <span
                        className="history-unavailable"
                        title="Local file copy is not stored in browser cache. Open the file from disk again."
                        data-testid="history-unavailable"
                      >
                        Unavailable
                      </span>
                    )}
                    <button
                      type="button"
                      className="history-remove-btn"
                      aria-label={`Remove ${entry.name} from history`}
                      onClick={() => onRemove(entry.id)}
                      data-testid="history-remove"
                    >
                      <IconClose size={13} />
                    </button>
                  </div>
                </li>
              ))}
            </ul>
          )}
        </>
      )}
    </section>
  );
}
