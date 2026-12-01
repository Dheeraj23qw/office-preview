import { useCallback, useEffect, useRef, useState } from 'react';
import { DocumentViewer } from './components/DocumentViewer.tsx';
import { HistoryPanel } from './components/HistoryPanel.tsx';
import { ErrorPanel, ProgressPanel } from './components/StatusPanels.tsx';
import { TabBar, type DocumentTab } from './components/TabBar.tsx';
import { UploadZone } from './components/UploadZone.tsx';
import { DocumentError, toDocumentError } from './core/errors.ts';
import {
  clearHistory,
  historyIdFor,
  loadHistory,
  removeHistoryEntry,
  reopenFromHistory,
  saveToHistory,
  type HistoryEntry,
} from './core/history.ts';
import { validateFile, type ValidationStage } from './core/validateFile.ts';

type PendingState =
  | { kind: 'idle' }
  | { kind: 'loading'; file: File; stage: ValidationStage; fraction: number | null }
  | { kind: 'error'; error: DocumentError };

export default function App() {
  const [tabs, setTabs] = useState<DocumentTab[]>([]);
  const [activeTabId, setActiveTabId] = useState<string | null>(null);
  const [pending, setPending] = useState<PendingState>({ kind: 'idle' });
  const [history, setHistory] = useState<HistoryEntry[]>([]);
  const [historyWarning, setHistoryWarning] = useState<string | undefined>();
  const abortRef = useRef<AbortController | null>(null);

  useEffect(() => {
    void loadHistory().then(({ entries, warning }) => {
      setHistory(entries);
      setHistoryWarning(warning);
    });
  }, []);

  const open = useCallback(async (file: File) => {
    const id = historyIdFor(file);
    const existing = tabs.find((t) => t.id === id);
    if (existing) {
      setPending({ kind: 'idle' });
      setActiveTabId(existing.id);
      return;
    }

    abortRef.current?.abort();
    const abort = new AbortController();
    abortRef.current = abort;
    window.__previewMetrics = undefined;
    setPending({ kind: 'loading', file, stage: 'reading', fraction: 0 });
    try {
      const doc = await validateFile(
        file,
        (stage, fraction) => !abort.signal.aborted && setPending({ kind: 'loading', file, stage, fraction: stage === 'validating' ? null : fraction }),
        abort.signal,
      );
      if (abort.signal.aborted) return;
      const tab: DocumentTab = { id, doc };
      setTabs((prev) => (prev.some((t) => t.id === id) ? prev : [...prev, tab]));
      setActiveTabId(id);
      setPending({ kind: 'idle' });
      void saveToHistory(doc.file, doc.kind).then(({ entries, warning }) => {
        setHistory(entries);
        setHistoryWarning(warning);
      });
    } catch (err) {
      if (abort.signal.aborted) return;
      const error = toDocumentError(err);
      window.__previewMetrics = { file: file.name, kind: '', validationMs: 0, renderMs: -1, summary: '', status: 'error', error: error.message };
      setPending({ kind: 'error', error });
    }
  }, [tabs]);

  const closeTab = useCallback((id: string) => {
    setTabs((prev) => {
      const idx = prev.findIndex((t) => t.id === id);
      if (idx < 0) return prev;
      const next = prev.filter((t) => t.id !== id);
      setActiveTabId((cur) => {
        if (cur !== id) return cur;
        if (next.length === 0) return null;
        return next[Math.min(idx, next.length - 1)].id;
      });
      return next;
    });
    if (tabs.length <= 1) window.__previewMetrics = undefined;
  }, [tabs.length]);

  const closeOtherTabs = useCallback((id: string) => {
    setTabs((prev) => prev.filter((t) => t.id === id));
    setActiveTabId(id);
  }, []);

  const closeAllTabs = useCallback(() => {
    abortRef.current?.abort();
    window.__previewMetrics = undefined;
    setTabs([]);
    setActiveTabId(null);
    setPending({ kind: 'idle' });
  }, []);

  const dismissPending = useCallback(() => {
    abortRef.current?.abort();
    window.__previewMetrics = undefined;
    setPending({ kind: 'idle' });
  }, []);

  const handleReopen = useCallback(async (entry: HistoryEntry) => {
    const { file, warning } = await reopenFromHistory(entry.id);
    if (warning) setHistoryWarning(warning);
    if (!file) {
      const { entries } = await loadHistory();
      setHistory(entries);
      return;
    }
    await open(file);
  }, [open]);

  const handleRemoveHistory = useCallback(async (id: string) => {
    const { entries, warning } = await removeHistoryEntry(id);
    setHistory(entries);
    setHistoryWarning(warning);
  }, []);

  const handleClearHistory = useCallback(async () => {
    const { warning } = await clearHistory();
    setHistory([]);
    setHistoryWarning(warning);
  }, []);

  // Allow dropping a new file anywhere while a document is open.
  useEffect(() => {
    const prevent = (e: DragEvent) => e.preventDefault();
    const drop = (e: DragEvent) => {
      e.preventDefault();
      const f = e.dataTransfer?.files?.[0];
      if (f) void open(f);
    };
    window.addEventListener('dragover', prevent);
    window.addEventListener('drop', drop);
    return () => {
      window.removeEventListener('dragover', prevent);
      window.removeEventListener('drop', drop);
    };
  }, [open]);

  const showingDoc = pending.kind === 'idle' && activeTabId !== null && tabs.some((t) => t.id === activeTabId);

  return (
    <div className={`app ${showingDoc ? 'has-doc' : ''}`}>
      <header className="app-header">
        <div className="brand">
          <span className="brand-mark" aria-hidden>◧</span>
          <div>
            <h1>Office Preview</h1>
            <p>DOCX · PPTX · XLSX in the browser — proof of concept</p>
          </div>
        </div>
        {tabs.length > 0 && (
          <label className="secondary-btn" data-testid="open-another">
            Open another…
            <input type="file" hidden accept=".docx,.pptx,.xlsx" onChange={(e) => { const f = e.target.files?.[0]; if (f) void open(f); e.target.value = ''; }} />
          </label>
        )}
      </header>
      <TabBar
        tabs={tabs}
        activeId={pending.kind === 'idle' ? activeTabId : null}
        onSelect={(id) => { setPending({ kind: 'idle' }); setActiveTabId(id); }}
        onClose={closeTab}
        onCloseOthers={closeOtherTabs}
        onCloseAll={closeAllTabs}
        onNewTab={() => { setPending({ kind: 'idle' }); setActiveTabId(null); }}
      />
      <main className="app-main">
        {pending.kind === 'loading' && (
          <ProgressPanel
            fileName={pending.file.name}
            stage={pending.stage === 'reading' ? `Reading file ${Math.round((pending.fraction ?? 0) * 100)}%` : 'Checking file type and structure…'}
            fraction={pending.fraction}
          />
        )}
        {pending.kind === 'error' && <ErrorPanel error={pending.error} onRetry={dismissPending} />}
        {pending.kind === 'idle' && activeTabId === null && (
          <div className="home-view">
            <UploadZone onFile={open} />
            <HistoryPanel
              entries={history}
              warning={historyWarning}
              onReopen={handleReopen}
              onRemove={handleRemoveHistory}
              onClear={handleClearHistory}
            />
          </div>
        )}
        {tabs.map((tab) => {
          const isActive = pending.kind === 'idle' && tab.id === activeTabId;
          return (
            <div key={tab.id} className={`tab-pane${isActive ? '' : ' inactive'}`} data-testid={`tab-pane-${tab.id}`}>
              <DocumentViewer doc={tab.doc} onClose={() => closeTab(tab.id)} />
            </div>
          );
        })}
      </main>
    </div>
  );
}
