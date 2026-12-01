import { DEFAULT_INDEXED, resolveColor } from './colors.ts';
import type { SheetMeta, SheetModel, WorkbookInfo } from './model.ts';
import { parseSheet, peekTabColor } from './sheet.ts';
import { streamTags } from './stream.ts';
import { parseStyles, parseTheme } from './styles.ts';
import { attr, boolAttr, decodeOoxmlEscapes, parseRels, tags, textAfter } from './xml.ts';
import { relsPathFor, resolvePartPath, ZipReader, type ZipLimits } from './zip.ts';

export interface WorkbookLimits extends ZipLimits {
  maxCellsPerSheet: number;
}

/**
 * Orchestrates parsing: workbook structure, styles, theme and shared strings up front,
 * worksheets lazily (one at a time, on demand).
 */
export class WorkbookParser {
  private readonly zip: ZipReader;
  private readonly limits: WorkbookLimits;
  private sheetParts: (string | null)[] = [];
  private info?: WorkbookInfo;

  constructor(bytes: Uint8Array, limits: WorkbookLimits) {
    this.zip = new ZipReader(bytes, limits);
    this.limits = limits;
  }

  open(onProgress?: (f: number) => void): WorkbookInfo {
    const t0 = performance.now();
    const rootRels = parseRels(this.zip.readText('_rels/.rels'));
    const officeDoc = [...rootRels.values()].find((r) => r.type.endsWith('/officeDocument'));
    const wbPart = officeDoc ? resolvePartPath('', officeDoc.target) : 'xl/workbook.xml';
    const wbXml = this.zip.readText(wbPart);
    if (!wbXml) throw new Error('Workbook part not found');
    const wbRels = parseRels(this.zip.readText(relsPathFor(wbPart)));

    let date1904 = false;
    const sheets: SheetMeta[] = [];
    this.sheetParts = [];
    for (const t of tags(wbXml)) {
      if (t.name === 'workbookPr' && !t.closing) date1904 = boolAttr(t.attrs, 'date1904');
      if (t.name === 'sheet' && !t.closing) {
        const rel = wbRels.get(attr(t.attrs, 'r:id') ?? '');
        const state = (attr(t.attrs, 'state') ?? 'visible') as SheetMeta['state'];
        const kind: SheetMeta['kind'] = rel?.type.endsWith('/worksheet') ? 'worksheet' : rel?.type.endsWith('/chartsheet') ? 'chartsheet' : 'other';
        sheets.push({ name: attr(t.attrs, 'name') ?? `Sheet${sheets.length + 1}`, state, kind });
        this.sheetParts.push(rel && !rel.external ? resolvePartPath(wbPart, rel.target) : null);
      }
    }
    const byType = (suffix: string) => {
      const r = [...wbRels.values()].find((x) => x.type.endsWith(suffix));
      return r ? resolvePartPath(wbPart, r.target) : undefined;
    };
    const theme = parseTheme(this.readOptional(byType('/theme')));
    const { styles, defaultFont } = parseStyles(this.readOptional(byType('/styles')), theme);

    const sharedStrings: string[] = [];
    const ssPart = byType('/sharedStrings');
    if (ssPart && this.zip.has(ssPart)) {
const MAX_SHARED_STRINGS = 2_000_000;

      let cur = '';
      let inSi = false, inRph = false;
      streamTags(
        this.zip,
        ssPart,
        (t, buf) => {
          if (t.name === 'si') {
            if (t.closing) {
              if (sharedStrings.length >= MAX_SHARED_STRINGS) throw new Error('Shared string table exceeds safety limit');
              sharedStrings.push(decodeOoxmlEscapes(cur));
              inSi = false;
            } else if (t.selfClosing) {
              if (sharedStrings.length >= MAX_SHARED_STRINGS) throw new Error('Shared string table exceeds safety limit');
              sharedStrings.push('');
            } else { inSi = true; cur = ''; }
          } else if (inSi) {
            if (t.name === 'rPh') inRph = !t.closing && !t.selfClosing;
            else if (t.name === 't' && !t.closing && !t.selfClosing && !inRph) cur += textAfter(buf, t.end);
          }
        },
        (d, total) => onProgress?.(total ? d / total : 0),
      );
    }

    const ctx = { theme, indexed: DEFAULT_INDEXED };
    sheets.forEach((s, i) => {
      const part = this.sheetParts[i];
      if (s.kind === 'worksheet' && part && this.zip.has(part)) {
        const tab = peekTabColor(this.zip, part);
        if (tab) s.tabColor = resolveColor(tab, ctx);
      }
    });

    this.info = { sheets, styles, sharedStrings, date1904, defaultFont, parseMs: performance.now() - t0 };
    return this.info;
  }

  parseSheet(index: number, onProgress?: (f: number) => void): SheetModel {
    if (!this.info) throw new Error('open() first');
    const part = this.sheetParts[index];
    const meta = this.info.sheets[index];
    if (!meta) throw new Error(`No sheet ${index}`);
    if (meta.kind !== 'worksheet' || !part || !this.zip.has(part)) {
      // Chart sheets and missing parts produce an empty grid with a note instead of failing.
      return emptySheet(index, meta.kind === 'chartsheet');
    }
    return parseSheet(this.zip, part, index, {
      date1904: this.info.date1904,
      maxCells: this.limits.maxCellsPerSheet,
      styleCount: this.info.styles.length,
      onProgress,
    });
  }

  private readOptional(part: string | undefined): string | undefined {
    return part && this.zip.has(part) ? this.zip.readText(part) : undefined;
  }
}

function emptySheet(index: number, chart: boolean): SheetModel {
  return {
    index, rowCount: 40, colCount: 12, rowPtr: new Int32Array(41), col: new Uint16Array(0), style: new Uint32Array(0),
    type: new Uint8Array(0), num: new Float64Array(0), localStrings: [], rowHeightIdx: new Int32Array(0), rowHeightPx: new Float32Array(0),
    colRanges: [], defaultRowHeightPx: 20, defaultColWidthPx: 64, merges: [], frozenRows: 0, frozenCols: 0, showGridLines: true,
    drawings: chart ? [{ kind: 'chart', from: { row: 1, col: 1, dx: 0, dy: 0 }, widthPx: 640, heightPx: 360, title: 'Chart sheet' }] : [],
    media: [], truncated: false, cellCount: 0, parseMs: 0,
  };
}
