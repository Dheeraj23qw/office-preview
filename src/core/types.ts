export type DocumentKind = 'docx' | 'pptx' | 'xlsx';

export interface ZipEntryInfo {
  name: string;
  compressedSize: number;
  uncompressedSize: number;
}

export interface DocumentWarning {
  code: 'MACROS_PRESENT' | 'ACTIVEX_PRESENT' | 'EMBEDDED_OBJECTS' | 'MIME_UNUSUAL' | 'EXTERNAL_LINKS';
  message: string;
}

/** A file that passed every pre-render check and is safe to hand to a renderer. */
export interface ValidatedDocument {
  file: File;
  kind: DocumentKind;
  data: ArrayBuffer;
  entries: ZipEntryInfo[];
  totalUncompressedBytes: number;
  warnings: DocumentWarning[];
  validationMs: number;
}

/** Facts a viewer reports once its first meaningful paint is done. */
export interface RenderStats {
  renderMs: number;
  /** e.g. "12 pages", "48 slides", "5 sheets". */
  summary: string;
  notes?: string[];
}

/** Contract every format viewer implements; keeps libraries swappable. */
export interface ViewerProps {
  doc: ValidatedDocument;
  onReady: (stats: RenderStats) => void;
  onError: (error: unknown) => void;
}
