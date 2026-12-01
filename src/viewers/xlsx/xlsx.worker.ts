/// <reference lib="webworker" />
/**
 * XLSX parsing runs here so a huge or hostile workbook can never freeze the UI thread.
 * The main thread terminates this worker on unmount, on timeout, or when a new file opens.
 */
import { WorkbookParser } from './parser/workbook.ts';
import type { SheetModel, WorkbookInfo } from './parser/model.ts';

export type WorkerRequest =
  | { type: 'open'; file: Blob; limits: { maxEntries: number; maxEntryBytes: number; maxTotalBytes: number; maxCellsPerSheet: number } }
  | { type: 'sheet'; index: number; requestId: number };

export type WorkerResponse =
  | { type: 'progress'; phase: 'open' | 'sheet'; fraction: number; index?: number }
  | { type: 'workbook'; info: WorkbookInfo }
  | { type: 'sheet'; model: SheetModel; requestId: number }
  | { type: 'error'; message: string; phase: 'open' | 'sheet'; requestId?: number };

let parser: WorkbookParser | null = null;
const post = (msg: WorkerResponse, transfer: Transferable[] = []) => (self as DedicatedWorkerGlobalScope).postMessage(msg, transfer);

self.onmessage = async (e: MessageEvent<WorkerRequest>) => {
  const msg = e.data;
  if (msg.type === 'open') {
    try {
      // Blob -> bytes inside the worker: the file never has to be copied through the UI thread.
      const bytes = new Uint8Array(await msg.file.arrayBuffer());
      parser = new WorkbookParser(bytes, msg.limits);
      let last = 0;
      const info = parser.open((f) => {
        if (f - last > 0.05) { last = f; post({ type: 'progress', phase: 'open', fraction: f }); }
      });
      post({ type: 'workbook', info });
    } catch (err) {
      post({ type: 'error', phase: 'open', message: (err as Error)?.message ?? String(err) });
    }
    return;
  }
  if (msg.type === 'sheet') {
    try {
      if (!parser) throw new Error('Workbook not open');
      let last = 0;
      const model = parser.parseSheet(msg.index, (f) => {
        if (f - last > 0.02) { last = f; post({ type: 'progress', phase: 'sheet', fraction: f, index: msg.index }); }
      });
      // Typed arrays and media move to the main thread zero-copy.
      const transfer: Transferable[] = [
        model.rowPtr.buffer, model.col.buffer, model.style.buffer, model.type.buffer, model.num.buffer,
        model.rowHeightIdx.buffer, model.rowHeightPx.buffer, ...model.media.map((m) => m.data),
      ];
      post({ type: 'sheet', model, requestId: msg.requestId }, transfer);
    } catch (err) {
      post({ type: 'error', phase: 'sheet', requestId: msg.requestId, message: (err as Error)?.message ?? String(err) });
    }
  }
};
