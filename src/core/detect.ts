/**
 * File-type detection and pre-render safety checks.
 *
 * Order matters: cheap checks first (size, extension, MIME), then content sniffing
 * (magic bytes), then ZIP central-directory inspection (no full decompression), and
 * finally the OOXML content-type of the main part. A file only reaches a renderer if the
 * extension, the MIME type and the actual package content all agree.
 *
 * This module is DOM-free so it can be unit-tested in Node.
 */
import { unzipSync } from 'fflate';
import { LIMITS } from '../config.ts';
import { DocumentError } from './errors.ts';
import type { DocumentKind, DocumentWarning, ZipEntryInfo } from './types.ts';

export const ACCEPTED_EXTENSIONS: Record<DocumentKind, string> = { docx: '.docx', pptx: '.pptx', xlsx: '.xlsx' };

export const OOXML_MIME: Record<DocumentKind, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
};

/** Browsers/OSes report these for Office files when they don't know better. */
const GENERIC_MIME = new Set(['', 'application/octet-stream', 'application/zip', 'application/x-zip-compressed', 'application/x-zip']);

const LEGACY_EXT = new Set(['doc', 'xls', 'ppt', 'pps', 'rtf']);
const MACRO_EXT = new Set(['docm', 'dotm', 'xlsm', 'xltm', 'xlsb', 'xlam', 'pptm', 'potm', 'ppsm', 'ppam']);

const MAIN_CONTENT_TYPES: Record<string, { kind: DocumentKind; macro: boolean }> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml': { kind: 'docx', macro: false },
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml': { kind: 'docx', macro: false },
  'application/vnd.ms-word.document.macroenabled.main+xml': { kind: 'docx', macro: true },
  'application/vnd.ms-word.template.macroenabledtemplate.main+xml': { kind: 'docx', macro: true },
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml': { kind: 'pptx', macro: false },
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml': { kind: 'pptx', macro: false },
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml': { kind: 'pptx', macro: false },
  'application/vnd.ms-powerpoint.presentation.macroenabled.main+xml': { kind: 'pptx', macro: true },
  'application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml': { kind: 'pptx', macro: true },
  'application/vnd.ms-powerpoint.template.macroenabled.main+xml': { kind: 'pptx', macro: true },
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml': { kind: 'xlsx', macro: false },
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml': { kind: 'xlsx', macro: false },
  'application/vnd.ms-excel.sheet.macroenabled.main+xml': { kind: 'xlsx', macro: true },
  'application/vnd.ms-excel.template.macroenabled.main+xml': { kind: 'xlsx', macro: true },
};

const KIND_LABEL: Record<DocumentKind, string> = { docx: 'Word document', pptx: 'PowerPoint presentation', xlsx: 'Excel workbook' };

export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
}

/** Stage 1: checks that need only file metadata. Returns the kind implied by the extension. */
export function checkMetadata(meta: { name: string; type: string; size: number }): { kind: DocumentKind; warnings: DocumentWarning[] } {
  const ext = extensionOf(meta.name);
  const warnings: DocumentWarning[] = [];

  if (MACRO_EXT.has(ext)) {
    throw new DocumentError('MACRO_FORMAT', `.${ext} files can contain executable macros and are not accepted. Save the file as .docx, .pptx or .xlsx and try again.`);
  }
  if (LEGACY_EXT.has(ext)) {
    throw new DocumentError('LEGACY_FORMAT', `.${ext} is a legacy binary Office format. Only .docx, .pptx and .xlsx are supported - re-save the file in the modern format.`);
  }
  if (ext !== 'docx' && ext !== 'pptx' && ext !== 'xlsx') {
    throw new DocumentError('UNSUPPORTED_TYPE', `${ext ? `.${ext}` : 'This'} file type is not supported. Upload a .docx, .pptx or .xlsx file.`);
  }
  const kind = ext as DocumentKind;

  if (meta.size === 0) throw new DocumentError('EMPTY_FILE', 'The file is empty (0 bytes).');
  if (meta.size > LIMITS.maxFileBytes) {
    throw new DocumentError('FILE_TOO_LARGE', `The file is ${formatBytes(meta.size)}. The maximum supported size is ${formatBytes(LIMITS.maxFileBytes)}.`);
  }

  const mime = (meta.type || '').toLowerCase();
  if (mime !== OOXML_MIME[kind]) {
    if (!GENERIC_MIME.has(mime)) {
      throw new DocumentError('MIME_MISMATCH', `The file is named .${ext} but its reported type is "${mime}".`);
    }
    if (mime) warnings.push({ code: 'MIME_UNUSUAL', message: `Generic MIME type "${mime}" reported; verified by content instead.` });
  }
  return { kind, warnings };
}

/** Stage 2: content checks on the actual bytes. */
export function inspectPackage(kind: DocumentKind, bytes: Uint8Array): { entries: ZipEntryInfo[]; total: number; warnings: DocumentWarning[] } {
  const ext = ACCEPTED_EXTENSIONS[kind];
  if (bytes.length >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    throw new DocumentError(
      'ENCRYPTED_OR_LEGACY',
      `This ${ext} file is password-protected (encrypted Office files are stored in a different container) or is a legacy .doc/.xls/.ppt file that was renamed. Remove the password or re-save as ${ext}.`,
    );
  }
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 0x03 || bytes[3] !== 0x04) {
    throw new DocumentError('NOT_A_ZIP', `The file is not a valid ${KIND_LABEL[kind]}. Its content does not have the Office Open XML (ZIP) signature.`);
  }

  // Walk the central directory. fflate only decompresses entries the filter accepts,
  // so this reads sizes/names without inflating anything except [Content_Types].xml.
  const entries: ZipEntryInfo[] = [];
  let total = 0;
  let unzipped: Record<string, Uint8Array>;
  try {
    unzipped = unzipSync(bytes, {
      filter: (f) => {
        entries.push({ name: f.name, compressedSize: f.size, uncompressedSize: f.originalSize });
        total += f.originalSize;
        if (entries.length > LIMITS.maxZipEntries) throw new DocumentError('ARCHIVE_LIMIT', `The package contains more than ${LIMITS.maxZipEntries} parts.`);
        if (f.originalSize > LIMITS.maxEntryUncompressedBytes) {
          throw new DocumentError('ARCHIVE_LIMIT', `Part "${f.name}" would expand to ${formatBytes(f.originalSize)}, above the ${formatBytes(LIMITS.maxEntryUncompressedBytes)} safety limit (possible zip bomb).`);
        }
        if (f.originalSize > LIMITS.ratioCheckMinBytes && f.originalSize / Math.max(1, f.size) > LIMITS.maxCompressionRatio) {
          throw new DocumentError('ARCHIVE_LIMIT', `Part "${f.name}" has a ${Math.round(f.originalSize / Math.max(1, f.size))}:1 compression ratio (possible zip bomb).`);
        }
        if (total > LIMITS.maxTotalUncompressedBytes) {
          throw new DocumentError('ARCHIVE_LIMIT', `The document would expand to more than ${formatBytes(LIMITS.maxTotalUncompressedBytes)} (possible zip bomb).`);
        }
        return f.name === '[Content_Types].xml' && f.originalSize < 4 * 1024 * 1024 && f.size < 4 * 1024 * 1024;
      },
    });
  } catch (err) {
    if (err instanceof DocumentError) throw err;
    throw new DocumentError('CORRUPTED_ARCHIVE', `The ${KIND_LABEL[kind]} is damaged or incomplete (the ZIP structure could not be read).`, String((err as Error)?.message ?? err));
  }

  const ct = unzipped['[Content_Types].xml'];
  if (!ct) throw new DocumentError('MISSING_MAIN_PART', 'The package has no [Content_Types].xml, so it is not a valid Office document.');
  const overrides = parseContentTypeOverrides(new TextDecoder().decode(ct));

  let main: { part: string; kind: DocumentKind; macro: boolean } | undefined;
  for (const [part, type] of overrides) {
    const lower = type.toLowerCase();
    const hit = Object.hasOwn(MAIN_CONTENT_TYPES, lower) ? MAIN_CONTENT_TYPES[lower] : undefined;
    if (hit) { main = { part: part.replace(/^\//, ''), ...hit }; break; }
  }
  if (!main) throw new DocumentError('MISSING_MAIN_PART', `No Word, PowerPoint or Excel main part was found. The file is damaged or is not a ${KIND_LABEL[kind]}.`);
  if (main.kind !== kind) {
    throw new DocumentError('TYPE_MISMATCH', `The file is named ${ext} but actually contains a ${KIND_LABEL[main.kind]}. Rename it to ${ACCEPTED_EXTENSIONS[main.kind]} if that is expected.`);
  }
  if (main.macro) {
    throw new DocumentError('MACRO_FORMAT', `The file is named ${ext} but contains a macro-enabled document. Macro-enabled files are not accepted.`);
  }
  const names = new Set(entries.map((e) => e.name));
  if (!names.has(main.part)) throw new DocumentError('MISSING_MAIN_PART', `The main part "${main.part}" is missing. The document is damaged.`);

  const warnings: DocumentWarning[] = [];
  if (entries.some((e) => /vbaProject\.bin$|vbaData\.xml$/i.test(e.name))) {
    warnings.push({ code: 'MACROS_PRESENT', message: 'Contains a VBA macro project. Macros are ignored and never executed by this viewer.' });
  }
  if (entries.some((e) => /\/activeX\//i.test(e.name))) {
    warnings.push({ code: 'ACTIVEX_PRESENT', message: 'Contains ActiveX controls. They are ignored and never executed.' });
  }
  // Charts store their data as an embedded workbook (Microsoft_Excel_*.xlsx); that is not an OLE object.
  if (entries.some((e) => /\/embeddings\//i.test(e.name) && !/\/embeddings\/Microsoft_Excel_(Sheet|Worksheet)\d*\.xlsx$/i.test(e.name))) {
    warnings.push({ code: 'EMBEDDED_OBJECTS', message: 'Contains embedded objects (OLE). Only their static preview images, if any, are shown.' });
  }
  return { entries, total, warnings };
}

function parseContentTypeOverrides(xml: string): [string, string][] {
  const out: [string, string][] = [];
  const re = /<(?:\w+:)?Override\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const partMatch = /PartName\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(m[1]);
    const typeMatch = /ContentType\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(m[1]);
    const part = partMatch?.[1] ?? partMatch?.[2];
    const type = typeMatch?.[1] ?? typeMatch?.[2];
    if (part && type) out.push([part, type]);
  }
  return out;
}

export function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  if (n < 1024 * 1024 * 1024) return `${(n / 1024 / 1024).toFixed(1)} MB`;
  return `${(n / 1024 / 1024 / 1024).toFixed(2)} GB`;
}
