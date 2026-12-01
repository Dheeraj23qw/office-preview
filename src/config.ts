/**
 * Central limits for untrusted document input. Tune per deployment.
 * Every limit fails closed with a user-facing error instead of letting a
 * hostile or pathological file exhaust the tab.
 */
export const LIMITS = {
  /** Max size of the uploaded file itself. */
  maxFileBytes: 50 * 1024 * 1024,
  /** Max number of entries in the OOXML (ZIP) package. */
  maxZipEntries: 20_000,
  /** Max declared uncompressed size of a single ZIP entry. */
  maxEntryUncompressedBytes: 400 * 1024 * 1024,
  /** Max declared uncompressed size of all ZIP entries together. */
  maxTotalUncompressedBytes: 800 * 1024 * 1024,
  /** Entries larger than this are checked against `maxCompressionRatio`. */
  ratioCheckMinBytes: 10 * 1024 * 1024,
  /** Typical OOXML XML compresses 5-30x; zip bombs are 1000x+. */
  maxCompressionRatio: 200,
  /** Abort rendering that has not finished within this window. */
  renderTimeoutMs: 90_000,
  /** XLSX: max cells materialised per sheet (protects worker memory). */
  maxCellsPerSheet: 6_000_000,
} as const;

export const ZOOM = { min: 0.25, max: 4, step: 0.1, default: 1 } as const;
