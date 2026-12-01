/**
 * Transfer-friendly workbook view model produced by the worker.
 * Cell data is columnar (typed arrays) so a multi-million-cell sheet moves to the
 * main thread zero-copy and costs ~17 bytes/cell.
 */

export interface BorderEdge {
  /** CSS shorthand without colour, e.g. "1px solid" */
  css: string;
  color: string;
}

/** A fully resolved, render-ready cell style (one per cellXfs entry). */
export interface CellStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSizePt: number;
  fontFamily?: string;
  hAlign?: string;
  vAlign?: string;
  wrap?: boolean;
  indent?: number;
  rotation?: number;
  borderTop?: BorderEdge;
  borderRight?: BorderEdge;
  borderBottom?: BorderEdge;
  borderLeft?: BorderEdge;
  numFmt: string;
}

export const CellType = {
  Empty: 0, // styled but no value
  Number: 1,
  SharedString: 2,
  LocalString: 3,
  Bool: 4,
  Error: 5,
  FormulaNoValue: 6,
} as const;

export interface SheetMeta {
  name: string;
  state: 'visible' | 'hidden' | 'veryHidden';
  kind: 'worksheet' | 'chartsheet' | 'other';
  tabColor?: string;
}

export interface WorkbookInfo {
  sheets: SheetMeta[];
  styles: CellStyle[];
  sharedStrings: string[];
  date1904: boolean;
  defaultFont: { family: string; sizePt: number };
  parseMs: number;
}

export interface Merge {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface AnchorPos {
  row: number;
  col: number;
  /** offsets in px */
  dy: number;
  dx: number;
}

export interface DrawingItem {
  kind: 'image' | 'chart' | 'shape';
  from: AnchorPos;
  /** Either a 'to' anchor or an explicit size in px. */
  to?: AnchorPos;
  widthPx?: number;
  heightPx?: number;
  /** image: index into SheetModel.media */
  mediaIndex?: number;
  /** chart: e.g. "bar", "line"; title if present */
  chartType?: string;
  title?: string;
}

export interface SheetModel {
  index: number;
  rowCount: number;
  colCount: number;
  /** Cells of row r are [rowPtr[r], rowPtr[r+1]) - sorted by column. */
  rowPtr: Int32Array;
  col: Uint16Array;
  style: Uint32Array;
  type: Uint8Array;
  /** Number value, bool (0/1), or index into sharedStrings / localStrings. */
  num: Float64Array;
  localStrings: string[];
  /** Sparse custom row heights: parallel arrays (px). Hidden rows have height 0. */
  rowHeightIdx: Int32Array;
  rowHeightPx: Float32Array;
  /** Column ranges with custom widths (px), hidden => 0. */
  colRanges: { min: number; max: number; widthPx: number }[];
  defaultRowHeightPx: number;
  defaultColWidthPx: number;
  merges: Merge[];
  frozenRows: number;
  frozenCols: number;
  showGridLines: boolean;
  drawings: DrawingItem[];
  media: { mime: string; data: ArrayBuffer }[];
  truncated: boolean;
  cellCount: number;
  parseMs: number;
}
