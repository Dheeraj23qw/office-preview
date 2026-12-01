import { OOXML_MIME } from './detect.ts';
import type { DocumentKind } from './types.ts';

const DB_NAME = 'office-preview-history';
const DB_VERSION = 1;
const STORE_NAME = 'documents';
const MAX_HISTORY_ENTRIES = 25;
/** Avoid blowing browser IndexedDB quota on single huge files; still record metadata. */
const MAX_CACHED_FILE_BYTES = 25 * 1024 * 1024;

export interface HistoryEntry {
  id: string;
  name: string;
  kind: DocumentKind;
  size: number;
  lastModified: number;
  lastOpenedAt: number;
  hasCachedFile: boolean;
}

interface StoredRecord extends HistoryEntry {
  blob?: Blob;
}

export interface HistoryResult {
  entries: HistoryEntry[];
  warning?: string;
}

export function historyIdFor(file: { name: string; size: number; lastModified: number }): string {
  return `${file.name}::${file.size}::${file.lastModified}`;
}

function toEntry(rec: StoredRecord): HistoryEntry {
  return {
    id: rec.id,
    name: rec.name,
    kind: rec.kind,
    size: rec.size,
    lastModified: rec.lastModified,
    lastOpenedAt: rec.lastOpenedAt,
    hasCachedFile: Boolean(rec.hasCachedFile && rec.blob && rec.blob.size > 0),
  };
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB is not available in this browser context.'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        store.createIndex('lastOpenedAt', 'lastOpenedAt', { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error('Failed to open IndexedDB.'));
    req.onblocked = () => reject(new Error('IndexedDB is blocked by another tab or browser policy.'));
  });
}

function formatStorageError(err: unknown): string {
  const name = (err as { name?: string })?.name ?? '';
  if (name === 'QuotaExceededError') {
    return 'Browser storage quota exceeded; file content could not be cached locally for reopen.';
  }
  if (name === 'SecurityError' || name === 'InvalidStateError') {
    return 'Browser storage is restricted in this session (e.g. private mode or blocked site data).';
  }
  return (err as Error)?.message || 'Local document history storage is unavailable.';
}

async function readAllSorted(db: IDBDatabase): Promise<HistoryEntry[]> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly');
    const store = tx.objectStore(STORE_NAME);
    const req = store.getAll();
    req.onsuccess = () => {
      const rows = (req.result as StoredRecord[]).map(toEntry);
      rows.sort((a, b) => b.lastOpenedAt - a.lastOpenedAt);
      resolve(rows);
    };
    req.onerror = () => reject(req.error);
  });
}

function txDone(tx: IDBTransaction): Promise<void> {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error ?? new Error('IndexedDB transaction aborted.'));
  });
}

export async function loadHistory(): Promise<HistoryResult> {
  let db: IDBDatabase | null = null;
  try {
    db = await openDb();
    const entries = await readAllSorted(db);
    return { entries };
  } catch (err) {
    return { entries: [], warning: formatStorageError(err) };
  } finally {
    db?.close();
  }
}

export async function saveToHistory(file: File, kind: DocumentKind): Promise<HistoryResult> {
  let db: IDBDatabase | null = null;
  const id = historyIdFor(file);
  const now = Date.now();
  const canCacheBlob = file.size > 0 && file.size <= MAX_CACHED_FILE_BYTES;
  let warning: string | undefined;

  try {
    db = await openDb();
    const record: StoredRecord = {
      id,
      name: file.name,
      kind,
      size: file.size,
      lastModified: file.lastModified,
      lastOpenedAt: now,
      hasCachedFile: canCacheBlob,
      blob: canCacheBlob ? file : undefined,
    };

    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put(record);
      await txDone(tx);
    } catch (err) {
      // QuotaExceededError on blob: retry metadata-only so user still sees history entry marked unavailable.
      warning = formatStorageError(err);
      const fallback: StoredRecord = { ...record, hasCachedFile: false, blob: undefined };
      const tx2 = db.transaction(STORE_NAME, 'readwrite');
      tx2.objectStore(STORE_NAME).put(fallback);
      await txDone(tx2);
    }

    if (!canCacheBlob && !warning) {
      warning = 'Files over 25 MB are listed in history without a cached copy.';
    }

    // Prune oldest entries beyond MAX_HISTORY_ENTRIES
    const all = await readAllSorted(db);
    if (all.length > MAX_HISTORY_ENTRIES) {
      const toDelete = all.slice(MAX_HISTORY_ENTRIES);
      const txDel = db.transaction(STORE_NAME, 'readwrite');
      const store = txDel.objectStore(STORE_NAME);
      for (const old of toDelete) store.delete(old.id);
      await txDone(txDel);
      return { entries: all.slice(0, MAX_HISTORY_ENTRIES), warning };
    }
    return { entries: all, warning };
  } catch (err) {
    return { entries: [], warning: formatStorageError(err) };
  } finally {
    db?.close();
  }
}

export async function reopenFromHistory(id: string): Promise<{ file: File | null; warning?: string }> {
  let db: IDBDatabase | null = null;
  try {
    db = await openDb();
    const rec = await new Promise<StoredRecord | undefined>((resolve, reject) => {
      const tx = db!.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(id);
      req.onsuccess = () => resolve(req.result as StoredRecord | undefined);
      req.onerror = () => reject(req.error);
    });
    if (!rec || !rec.hasCachedFile || !rec.blob || rec.blob.size === 0) {
      if (rec && rec.hasCachedFile) {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).put({ ...rec, hasCachedFile: false, blob: undefined });
        await txDone(tx);
      }
      return { file: null, warning: 'The cached local copy is no longer available. Please select the file again.' };
    }
    const file = new File([rec.blob], rec.name, {
      type: rec.blob.type || OOXML_MIME[rec.kind],
      lastModified: rec.lastModified,
    });
    return { file };
  } catch (err) {
    return { file: null, warning: formatStorageError(err) };
  } finally {
    db?.close();
  }
}

export async function removeHistoryEntry(id: string): Promise<HistoryResult> {
  let db: IDBDatabase | null = null;
  try {
    db = await openDb();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).delete(id);
    await txDone(tx);
    return { entries: await readAllSorted(db) };
  } catch (err) {
    return { entries: [], warning: formatStorageError(err) };
  } finally {
    db?.close();
  }
}

export async function clearHistory(): Promise<{ warning?: string }> {
  let db: IDBDatabase | null = null;
  try {
    db = await openDb();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).clear();
    await txDone(tx);
    return {};
  } catch (err) {
    return { warning: formatStorageError(err) };
  } finally {
    db?.close();
  }
}
