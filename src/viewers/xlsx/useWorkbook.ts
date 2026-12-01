import { useCallback, useEffect, useRef, useState } from 'react';
import { LIMITS } from '../../config.ts';
import { DocumentError } from '../../core/errors.ts';
import type { SheetModel, WorkbookInfo } from './parser/model.ts';
import type { WorkerRequest, WorkerResponse } from './xlsx.worker.ts';

/** Keep at most this many parsed sheets in memory; others are re-parsed on demand. */
const SHEET_CACHE_SIZE = 3;

export interface WorkbookState {
  info: WorkbookInfo | null;
  sheet: SheetModel | null;
  activeIndex: number;
  loadingSheet: boolean;
  progress: { phase: 'open' | 'sheet'; fraction: number } | null;
  error: DocumentError | null;
}

/** Owns the XLSX worker: open, lazy sheet loading, LRU cache, timeouts and teardown. */
export function useWorkbook(file: Blob) {
  const [state, setState] = useState<WorkbookState>({ info: null, sheet: null, activeIndex: -1, loadingSheet: false, progress: null, error: null });
  const workerRef = useRef<Worker | null>(null);
  const cache = useRef(new Map<number, SheetModel>());
  const pending = useRef<{ id: number; index: number; timer: number } | null>(null);
  const reqId = useRef(0);

  const fail = useCallback((message: string, detail?: string) => {
    workerRef.current?.terminate();
    workerRef.current = null;
    setState((s) => ({ ...s, loadingSheet: false, progress: null, error: new DocumentError('RENDER_FAILED', message, detail) }));
  }, []);

  const requestSheet = useCallback(
    (index: number) => {
      const hit = cache.current.get(index);
      if (hit) {
        // refresh LRU position
        cache.current.delete(index);
        cache.current.set(index, hit);
        setState((s) => ({ ...s, sheet: hit, activeIndex: index, loadingSheet: false }));
        return;
      }
      const worker = workerRef.current;
      if (!worker) return;
      if (pending.current) window.clearTimeout(pending.current.timer);
      const id = ++reqId.current;
      const timer = window.setTimeout(() => fail('Reading this worksheet took too long and was stopped.'), LIMITS.renderTimeoutMs);
      pending.current = { id, index, timer };
      setState((s) => ({ ...s, activeIndex: index, loadingSheet: true, progress: { phase: 'sheet', fraction: 0 } }));
      worker.postMessage({ type: 'sheet', index, requestId: id } satisfies WorkerRequest);
    },
    [fail],
  );

  useEffect(() => {
    const worker = new Worker(new URL('./xlsx.worker.ts', import.meta.url), { type: 'module', name: 'xlsx-parser' });
    const cacheMap = cache.current;
    workerRef.current = worker;
    cacheMap.clear();
    const openTimer = window.setTimeout(() => fail('Opening the workbook took too long and was stopped.'), LIMITS.renderTimeoutMs);

    worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
      const msg = e.data;
      if (msg.type === 'progress') {
        setState((s) => ({ ...s, progress: { phase: msg.phase, fraction: msg.fraction } }));
      } else if (msg.type === 'workbook') {
        window.clearTimeout(openTimer);
        const first = msg.info.sheets.findIndex((s) => s.state === 'visible');
        setState((s) => ({ ...s, info: msg.info, progress: null }));
        requestSheet(first < 0 ? 0 : first);
      } else if (msg.type === 'sheet') {
        if (pending.current?.id !== msg.requestId) return; // superseded by a newer tab click
        window.clearTimeout(pending.current.timer);
        pending.current = null;
        cacheMap.set(msg.model.index, msg.model);
        while (cacheMap.size > SHEET_CACHE_SIZE) cacheMap.delete(cacheMap.keys().next().value!);
        setState((s) => ({ ...s, sheet: msg.model, activeIndex: msg.model.index, loadingSheet: false, progress: null }));
      } else if (msg.type === 'error') {
        window.clearTimeout(openTimer);
        if (msg.phase === 'sheet' && msg.requestId !== pending.current?.id) return;
        fail(msg.phase === 'open' ? 'The workbook is damaged or uses an unsupported structure.' : 'This worksheet could not be read.', msg.message);
      }
    };
    worker.onerror = (e) => {
      e.preventDefault();
      fail('The spreadsheet parser stopped unexpectedly.', e.message);
    };
    worker.postMessage({
      type: 'open',
      file,
      limits: {
        maxEntries: LIMITS.maxZipEntries,
        maxEntryBytes: LIMITS.maxEntryUncompressedBytes,
        maxTotalBytes: LIMITS.maxTotalUncompressedBytes,
        maxCellsPerSheet: LIMITS.maxCellsPerSheet,
      },
    } satisfies WorkerRequest);

    return () => {
      window.clearTimeout(openTimer);
      if (pending.current) window.clearTimeout(pending.current.timer);
      pending.current = null;
      worker.terminate();
      workerRef.current = null;
      cacheMap.clear();
    };
  }, [file, fail, requestSheet]);

  return { ...state, selectSheet: requestSheet };
}
