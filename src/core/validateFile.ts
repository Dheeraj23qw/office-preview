import { DocumentError } from './errors.ts';
import { checkMetadata, inspectPackage } from './detect.ts';
import type { ValidatedDocument } from './types.ts';

export type ValidationStage = 'reading' | 'validating';
export type ProgressFn = (stage: ValidationStage, fraction: number) => void;

/** Read a File with progress events (useful for large files on slow disks / network shares). */
export function readFileWithProgress(file: File, onProgress: (fraction: number) => void, signal?: AbortSignal): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onprogress = (e) => e.lengthComputable && onProgress(e.loaded / e.total);
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(new DocumentError('READ_FAILED', 'The browser could not read the file. It may have been moved or is locked by another program.'));
    reader.onabort = () => reject(new DOMException('Aborted', 'AbortError'));
    signal?.addEventListener('abort', () => reader.abort(), { once: true });
    reader.readAsArrayBuffer(file);
  });
}

/** Full validation pipeline used by the UI. Throws DocumentError on any problem. */
export async function validateFile(file: File, onProgress: ProgressFn, signal?: AbortSignal): Promise<ValidatedDocument> {
  const { kind, warnings: metaWarnings } = checkMetadata(file);
  const data = await readFileWithProgress(file, (f) => onProgress('reading', f), signal);
  onProgress('validating', 1);
  const t0 = performance.now();
  const { entries, total, warnings } = inspectPackage(kind, new Uint8Array(data));
  return {
    file,
    kind,
    // XLSX is parsed in a dedicated Web Worker from `file`; drop the main-thread buffer immediately.
    data: kind === 'xlsx' ? new ArrayBuffer(0) : data,
    entries,
    totalUncompressedBytes: total,
    warnings: [...metaWarnings, ...warnings],
    validationMs: performance.now() - t0,
  };
}
