import { parseDrawing } from './drawing.ts';
import { CellType, type DrawingItem, type Merge, type SheetModel } from './model.ts';
import { fastAttr, streamTags } from './stream.ts';
import { attr, boolAttr, decodeOoxmlEscapes, numAttr, parseRels, textAfter } from './xml.ts';
import { relsPathFor, resolvePartPath, type ZipReader } from './zip.ts';

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

/** Excel column width (characters of max-digit-width) -> pixels, for a 7px max digit width. */
export function colWidthToPx(w: number): number {
  return Math.max(0, Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7));
}
export const ptToPx = (pt: number) => (pt * 96) / 72;

/** "AB12" -> { row: 11, col: 27 } (0-based). Returns null for malformed refs. */
export function parseRef(ref: string): { row: number; col: number } | null {
  let col = 0;
  let i = 0;
  const n = ref.length;
  for (; i < n; i++) {
    const c = ref.charCodeAt(i);
    if (c === 36) continue; // $
    const u = c & ~32;
    if (u >= 65 && u <= 90) col = col * 26 + (u - 64);
    else break;
  }
  let row = 0;
  for (; i < n; i++) {
    const c = ref.charCodeAt(i);
    if (c === 36) continue;
    if (c < 48 || c > 57) return null;
    row = row * 10 + (c - 48);
  }
  if (col === 0 || row === 0) return null;
  return { row: row - 1, col: col - 1 };
}

export function parseRange(ref: string): Merge | null {
  const [a, b] = ref.split(':');
  const p = parseRef(a);
  const q = b ? parseRef(b) : p;
  if (!p || !q) return null;
  return { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
}

export function isoToSerial(iso: string, date1904: boolean): number {
  const ms = Date.parse(/[zZ]|[+-]\d\d:?\d\d$/.test(iso) || !iso.includes('T') ? iso : `${iso}Z`);
  if (!Number.isFinite(ms)) return NaN;
  const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  return (ms - base) / 86_400_000;
}

/** Columnar cell storage with one capacity check per cell (monomorphic, JIT-friendly). */
class CellColumns {
  length = 0;
  rows = new Int32Array(1 << 14);
  cols = new Uint16Array(1 << 14);
  styles = new Uint32Array(1 << 14);
  types = new Uint8Array(1 << 14);
  nums = new Float64Array(1 << 14);
  push(r: number, c: number, s: number, t: number, v: number) {
    if (this.length === this.rows.length) this.grow();
    const i = this.length++;
    this.rows[i] = r;
    this.cols[i] = c;
    this.styles[i] = s;
    this.types[i] = t;
    this.nums[i] = v;
  }
  private grow() {
    const n = this.rows.length * 2;
    const r = new Int32Array(n); r.set(this.rows); this.rows = r;
    const c = new Uint16Array(n); c.set(this.cols); this.cols = c;
    const s = new Uint32Array(n); s.set(this.styles); this.styles = s;
    const t = new Uint8Array(n); t.set(this.types); this.types = t;
    const v = new Float64Array(n); v.set(this.nums); this.nums = v;
  }
}

/** Read just the sheet header (before sheetData) to get the tab colour cheaply. */
export function peekTabColor(zip: ZipReader, part: string): { rgb?: string; theme?: number; tint?: number; indexed?: number } | undefined {
  let out: { rgb?: string; theme?: number; tint?: number; indexed?: number } | undefined;
  try {
    streamTags(zip, part, (t) => {
      if (t.name === 'tabColor' && !t.closing) {
        out = { rgb: attr(t.attrs, 'rgb'), theme: numAttr(t.attrs, 'theme'), tint: numAttr(t.attrs, 'tint'), indexed: numAttr(t.attrs, 'indexed') };
        return false;
      }
      if (t.name === 'sheetData' || t.name === 'sheetFormatPr' || t.name === 'cols') return false;
    });
  } catch {
    /* header peek is best-effort */
  }
  return out;
}

export interface SheetParseOptions {
  date1904: boolean;
  maxCells: number;
  styleCount: number;
  onProgress?: (fraction: number) => void;
}

export function parseSheet(zip: ZipReader, part: string, index: number, opts: SheetParseOptions): SheetModel {
  const t0 = performance.now();
  const cells = new CellColumns();
  const localStrings: string[] = [];
  // Inline strings repeat a lot (status columns, categories); dedupe while the map stays small.
  const seen = new Map<string, number>();
  const addString = (str: string): number => {
    const hit = seen.get(str);
    if (hit !== undefined) return hit;
    localStrings.push(str);
    if (seen.size < 100_000) seen.set(str, localStrings.length - 1);
    return localStrings.length - 1;
  };
  const rowHeightIdx: number[] = [];
  const rowHeightPx: number[] = [];
  const colRanges: { min: number; max: number; widthPx: number }[] = [];
  const merges: Merge[] = [];
  let defaultRowHeightPx = 20;
  let defaultColWidthPx = 64;
  let frozenRows = 0, frozenCols = 0;
  let showGridLines = true;
  let drawingRel: string | undefined;
  let truncated = false;
  let sorted = true;

  let curRow = -1;
  let lastRow = -1, lastCol = -1;
  let maxRow = -1, maxCol = -1;
  // cell state
  let cRow = 0, cCol = 0, cStyle = 0, cType = '';
  let cValue: string | undefined, cFormula: string | undefined, cInline = '';
  let inCell = false, inIs = false, inRph = false;
  let inSheetData = false;

  const commit = () => {
    let t: number;
    let v = 0;
    switch (cType) {
      case 's':
        t = CellType.SharedString;
        v = cValue === undefined ? NaN : Number(cValue);
        if (!Number.isFinite(v)) t = CellType.Empty;
        break;
      case 'str':
      case 'inlineStr': {
        const s = cType === 'inlineStr' ? cInline : cValue;
        if (s === undefined || (s === '' && cFormula && cType === 'str' && cValue === undefined)) {
          t = cFormula ? CellType.FormulaNoValue : CellType.Empty;
          if (cFormula) { v = addString(`=${cFormula}`); }
        } else { t = CellType.LocalString; v = addString(decodeOoxmlEscapes(s)); }
        break;
      }
      case 'b':
        t = CellType.Bool;
        v = cValue === '1' || cValue === 'true' ? 1 : 0;
        break;
      case 'e':
        t = CellType.Error;
        v = addString(cValue ?? '#N/A');
        break;
      case 'd':
        t = CellType.Number;
        v = cValue ? isoToSerial(cValue, opts.date1904) : NaN;
        if (!Number.isFinite(v)) { t = CellType.LocalString; v = addString(cValue ?? ''); }
        break;
      default:
        if (cValue !== undefined && cValue !== '') {
          v = Number(cValue);
          t = CellType.Number;
          if (!Number.isFinite(v)) { t = CellType.LocalString; v = addString(cValue); }
        } else if (cFormula) {
          t = CellType.FormulaNoValue;
          v = addString(`=${cFormula}`);
        } else if (cStyle !== 0) t = CellType.Empty;
        else return; // empty, unstyled: nothing to store
    }
    if (cRow < lastRow || (cRow === lastRow && cCol <= lastCol)) sorted = false;
    lastRow = cRow;
    lastCol = cCol;
    if (cRow > maxRow) maxRow = cRow;
    if (cCol > maxCol) maxCol = cCol;
    cells.push(cRow, cCol, cStyle < opts.styleCount ? cStyle : 0, t, v);
  };

  streamTags(
    zip,
    part,
    (tg, buf) => {
      const n = tg.name;
      if (inCell) {
        if (n === 'c' && tg.closing) { inCell = false; commit(); }
        else if (n === 'v' && !tg.closing && !tg.selfClosing) cValue = textAfter(buf, tg.end);
        else if (n === 'f' && !tg.closing && !tg.selfClosing) cFormula = textAfter(buf, tg.end);
        else if (n === 'is') inIs = !tg.closing;
        else if (n === 'rPh') inRph = !tg.closing && !tg.selfClosing;
        else if (n === 't' && inIs && !inRph && !tg.closing && !tg.selfClosing) cInline += textAfter(buf, tg.end);
        return;
      }
      if (inSheetData) {
        if (n === 'row' && !tg.closing) {
          const r = fastAttr(tg.attrs, 'r');
          curRow = r !== undefined ? Number(r) - 1 : curRow + 1;
          lastCol = -1;
          if (!(curRow >= 0) || curRow >= MAX_ROWS) return false;
          const hiddenAttr = fastAttr(tg.attrs, 'hidden');
          const hidden = hiddenAttr === '1' || hiddenAttr === 'true';
          const htAttr = fastAttr(tg.attrs, 'ht');
          const ht = htAttr !== undefined ? Number(htAttr) : NaN;
          if (hidden || Number.isFinite(ht)) {
            rowHeightIdx.push(curRow);
            rowHeightPx.push(hidden ? 0 : ptToPx(ht));
          }
          return;
        }
        if (n === 'c' && !tg.closing) {
          const ref = fastAttr(tg.attrs, 'r');
          const p = ref ? parseRef(ref) : null;
          cRow = p?.row ?? Math.max(curRow, 0);
          cCol = p?.col ?? lastCol + 1;
          if (cCol >= MAX_COLS) cCol = MAX_COLS - 1;
          const sAttr = fastAttr(tg.attrs, 's');
          cStyle = sAttr ? Number(sAttr) || 0 : 0;
          cType = fastAttr(tg.attrs, 't') ?? 'n';
          cValue = undefined;
          cFormula = undefined;
          cInline = '';
          inIs = false;
          inRph = false;
          if (tg.selfClosing) commit();
          else inCell = true;
          if (cells.length >= opts.maxCells) { truncated = true; return false; }
          return;
        }
        if (n === 'sheetData' && tg.closing) inSheetData = false;
        return;
      }
      switch (n) {
        case 'sheetData':
          if (!tg.closing && !tg.selfClosing) inSheetData = true;
          break;
        case 'sheetView':
          if (!tg.closing) showGridLines = attr(tg.attrs, 'showGridLines') !== '0' && attr(tg.attrs, 'showGridLines') !== 'false';
          break;
        case 'pane': {
          const state = attr(tg.attrs, 'state');
          if (state === 'frozen' || state === 'frozenSplit') {
            frozenCols = Math.max(0, Math.floor(numAttr(tg.attrs, 'xSplit') ?? 0));
            frozenRows = Math.max(0, Math.floor(numAttr(tg.attrs, 'ySplit') ?? 0));
          }
          break;
        }
        case 'sheetFormatPr': {
          const drh = numAttr(tg.attrs, 'defaultRowHeight');
          if (drh) defaultRowHeightPx = ptToPx(drh);
          const dcw = numAttr(tg.attrs, 'defaultColWidth');
          const bcw = numAttr(tg.attrs, 'baseColWidth');
          if (dcw) defaultColWidthPx = colWidthToPx(dcw);
          else if (bcw && bcw !== 8) defaultColWidthPx = Math.ceil((bcw * 7 + 5) / 8) * 8;
          break;
        }
        case 'col': {
          if (tg.closing) break;
          const min = (numAttr(tg.attrs, 'min') ?? 1) - 1;
          const max = Math.min((numAttr(tg.attrs, 'max') ?? min + 1) - 1, MAX_COLS - 1);
          const width = numAttr(tg.attrs, 'width');
          const hidden = boolAttr(tg.attrs, 'hidden');
          if (hidden || width !== undefined) colRanges.push({ min, max, widthPx: hidden ? 0 : colWidthToPx(width!) });
          break;
        }
        case 'mergeCell': {
          const ref = attr(tg.attrs, 'ref');
          const m = ref ? parseRange(ref) : null;
          if (m && (m.r1 !== m.r2 || m.c1 !== m.c2) && merges.length < 200_000) merges.push(m);
          break;
        }
        case 'drawing':
          if (!tg.closing) drawingRel = attr(tg.attrs, 'r:id');
          break;
      }
    },
    (done, total) => opts.onProgress?.(total ? Math.min(1, done / total) : 0),
  );

  // Drawings (images + chart placeholders)
  let drawings: DrawingItem[] = [];
  let media: { mime: string; data: ArrayBuffer }[] = [];
  if (drawingRel) {
    const rel = parseRels(zip.readText(relsPathFor(part))).get(drawingRel);
    if (rel && !rel.external) {
      try {
        const d = parseDrawing(zip, resolvePartPath(part, rel.target));
        drawings = d.items;
        media = d.media;
      } catch {
        /* a broken drawing must not prevent showing cell data */
      }
    }
  }

  // Build CSR-style row index. Sort first if the producer wrote cells out of order.
  const n = cells.length;
  // Exact-length copies own their buffers, so they can be transferred zero-copy.
  let rowArr = cells.rows.slice(0, n);
  let colArr = cells.cols.slice(0, n);
  let styleArr = cells.styles.slice(0, n);
  let typeArr = cells.types.slice(0, n);
  let numArr = cells.nums.slice(0, n);
  if (!sorted) {
    const order = new Uint32Array(n);
    for (let i = 0; i < n; i++) order[i] = i;
    order.sort((a, b) => rowArr[a] - rowArr[b] || colArr[a] - colArr[b]);
    const perm = <T extends Int32Array | Uint16Array | Uint32Array | Uint8Array | Float64Array>(src: T): T => {
      const out = new (src.constructor as new (n: number) => T)(n);
      for (let i = 0; i < n; i++) out[i] = src[order[i]];
      return out;
    };
    rowArr = perm(rowArr);
    colArr = perm(colArr);
    styleArr = perm(styleArr);
    typeArr = perm(typeArr);
    numArr = perm(numArr);
  }
  for (const m of merges) {
    if (m.r2 > maxRow) maxRow = Math.min(m.r2, MAX_ROWS - 1);
    if (m.c2 > maxCol) maxCol = Math.min(m.c2, MAX_COLS - 1);
  }
  for (const d of drawings) {
    const end = d.to ?? d.from;
    if (end.row > maxRow) maxRow = Math.min(end.row + 1, MAX_ROWS - 1);
    if (end.col > maxCol) maxCol = Math.min(end.col + 1, MAX_COLS - 1);
  }
  // Show a margin of empty grid around the used range, like a spreadsheet app does.
  const rowCount = Math.min(MAX_ROWS, Math.max(maxRow + 1 + 20, 100, frozenRows + 1));
  const colCount = Math.min(MAX_COLS, Math.max(maxCol + 1 + 4, 26, frozenCols + 1));
  const rowPtr = new Int32Array(rowCount + 1);
  for (let i = 0; i < n; i++) rowPtr[rowArr[i] + 1]++;
  for (let r = 0; r < rowCount; r++) rowPtr[r + 1] += rowPtr[r];

  return {
    index,
    rowCount,
    colCount,
    rowPtr,
    col: colArr,
    style: styleArr,
    type: typeArr,
    num: numArr,
    localStrings,
    rowHeightIdx: Int32Array.from(rowHeightIdx.filter((r) => r < rowCount)),
    rowHeightPx: Float32Array.from(rowHeightPx.filter((_, i) => rowHeightIdx[i] < rowCount)),
    colRanges,
    defaultRowHeightPx,
    defaultColWidthPx,
    merges,
    frozenRows: Math.min(frozenRows, rowCount),
    frozenCols: Math.min(frozenCols, colCount),
    showGridLines,
    drawings,
    media,
    truncated,
    cellCount: n,
    parseMs: performance.now() - t0,
  };
}
