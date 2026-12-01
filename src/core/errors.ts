export type DocumentErrorCode =
  | 'EMPTY_FILE'
  | 'FILE_TOO_LARGE'
  | 'UNSUPPORTED_TYPE'
  | 'LEGACY_FORMAT'
  | 'MACRO_FORMAT'
  | 'MIME_MISMATCH'
  | 'ENCRYPTED_OR_LEGACY'
  | 'NOT_A_ZIP'
  | 'CORRUPTED_ARCHIVE'
  | 'ARCHIVE_LIMIT'
  | 'TYPE_MISMATCH'
  | 'MISSING_MAIN_PART'
  | 'READ_FAILED'
  | 'RENDER_FAILED'
  | 'RENDER_TIMEOUT';

const TITLES: Record<DocumentErrorCode, string> = {
  EMPTY_FILE: 'Empty file',
  FILE_TOO_LARGE: 'File too large',
  UNSUPPORTED_TYPE: 'Unsupported file type',
  LEGACY_FORMAT: 'Legacy Office format',
  MACRO_FORMAT: 'Macro-enabled format not allowed',
  MIME_MISMATCH: 'File type does not match',
  ENCRYPTED_OR_LEGACY: 'Protected or legacy file',
  NOT_A_ZIP: 'Not a valid Office document',
  CORRUPTED_ARCHIVE: 'Corrupted document',
  ARCHIVE_LIMIT: 'Document rejected for safety',
  TYPE_MISMATCH: 'File content does not match extension',
  MISSING_MAIN_PART: 'Corrupted document',
  READ_FAILED: 'Could not read file',
  RENDER_FAILED: 'Could not display document',
  RENDER_TIMEOUT: 'Rendering timed out',
};

/** An expected, user-explainable failure. Anything else is treated as a renderer crash. */
export class DocumentError extends Error {
  readonly code: DocumentErrorCode;
  readonly title: string;
  readonly detail?: string;

  constructor(code: DocumentErrorCode, message: string, detail?: string) {
    super(message);
    this.name = 'DocumentError';
    this.code = code;
    this.title = TITLES[code];
    this.detail = detail;
  }
}

/** Normalise anything thrown by a third-party renderer into a safe, displayable error. */
export function toDocumentError(err: unknown): DocumentError {
  if (err instanceof DocumentError) return err;
  const raw = err instanceof Error ? err.message : String(err);
  return new DocumentError(
    'RENDER_FAILED',
    'The document could not be rendered. It may be corrupted or use features this viewer does not support.',
    // Detail is shown as plain text only (never as HTML) and trimmed.
    raw.slice(0, 300),
  );
}
