import { format, formatColor, isDateFormat } from 'numfmt';
import { CellType, type CellStyle, type SheetModel } from './parser/model.ts';

export interface DisplayValue {
  text: string;
  /** Number-format colour override, e.g. [Red] */
  color?: string;
  /** Default horizontal alignment when the style doesn't specify one. */
  align: 'left' | 'right' | 'center';
  isFormula?: boolean;
}

const NAMED_COLORS: Record<string, string> = { red: '#FF0000', blue: '#0000FF', green: '#00A000', black: '#000000', white: '#FFFFFF', yellow: '#FFFF00', magenta: '#FF00FF', cyan: '#00FFFF' };
const dateCache = new Map<string, boolean>();

/** Format one cell exactly once, on demand (only visible cells are ever formatted). */
export function formatCell(sheet: SheetModel, i: number, styles: CellStyle[], shared: string[], date1904: boolean): DisplayValue {
  const t = sheet.type[i];
  const v = sheet.num[i];
  const st = styles[sheet.style[i]] ?? styles[0];
  switch (t) {
    case CellType.Empty:
      return { text: '', align: 'left' };
    case CellType.SharedString:
      return { text: shared[v] ?? '', align: 'left' };
    case CellType.LocalString:
      return { text: sheet.localStrings[v] ?? '', align: 'left' };
    case CellType.Bool:
      return { text: v ? 'TRUE' : 'FALSE', align: 'center' };
    case CellType.Error:
      return { text: sheet.localStrings[v] ?? '#ERROR', align: 'center' };
    case CellType.FormulaNoValue:
      return { text: sheet.localStrings[v] ?? '', align: 'left', isFormula: true };
    default: {
      const pattern = st?.numFmt || 'General';
      let isDate = dateCache.get(pattern);
      if (isDate === undefined) {
        try { isDate = isDateFormat(pattern); } catch { isDate = false; }
        dateCache.set(pattern, isDate);
      }
      const value = isDate && date1904 ? v + 1462 : v;
      let text: string;
      let color: string | undefined;
      try {
        text = format(pattern, value, { throws: false, nbsp: false });
        const c = formatColor(pattern, value, { throws: false });
        if (typeof c === 'string') {
          const lower = c.toLowerCase();
          color = Object.hasOwn(NAMED_COLORS, lower) ? NAMED_COLORS[lower] : c.startsWith('#') ? c : undefined;
        }
      } catch {
        text = String(v);
      }
      return { text, color, align: 'right' };
    }
  }
}
