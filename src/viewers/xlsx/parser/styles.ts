import { getFormatFromId } from 'numfmt';
import { DEFAULT_INDEXED, DEFAULT_THEME, resolveColor, type ColorContext, type RawColor } from './colors.ts';
import type { BorderEdge, CellStyle } from './model.ts';
import { attr, boolAttr, numAttr, tags } from './xml.ts';

/** theme1.xml -> colours in SpreadsheetML index order (lt1, dk1, lt2, dk2, accents, links). */
export function parseTheme(xml: string | undefined): string[] {
  if (!xml) return DEFAULT_THEME;
  const order = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const found: Record<string, string> = {};
  let current: string | null = null;
  let inScheme = false;
  for (const t of tags(xml)) {
    if (t.name === 'clrScheme') { inScheme = !t.closing; if (t.closing) break; continue; }
    if (!inScheme) continue;
    if (order.includes(t.name)) { current = t.closing ? null : t.name; continue; }
    if (current && !t.closing && (t.name === 'srgbClr' || t.name === 'sysClr')) {
      const v = t.name === 'srgbClr' ? attr(t.attrs, 'val') : attr(t.attrs, 'lastClr') ?? (attr(t.attrs, 'val') === 'window' ? 'FFFFFF' : '000000');
      if (v && !found[current]) found[current] = v;
    }
  }
  const scheme = order.map((k, i) => found[k] ?? [DEFAULT_THEME[1], DEFAULT_THEME[0], DEFAULT_THEME[3], DEFAULT_THEME[2], ...DEFAULT_THEME.slice(4)][i]);
  // SpreadsheetML swaps the first two pairs: theme index 0 = lt1, 1 = dk1, 2 = lt2, 3 = dk2.
  return [scheme[1], scheme[0], scheme[3], scheme[2], ...scheme.slice(4)];
}

interface RawFont { b?: boolean; i?: boolean; u?: boolean; strike?: boolean; sz?: number; name?: string; color?: RawColor }
interface RawFill { pattern?: string; fg?: RawColor; bg?: RawColor; gradient?: RawColor }
type Edge = { style?: string; color?: RawColor };
interface RawBorder { left?: Edge; right?: Edge; top?: Edge; bottom?: Edge }
interface RawXf { numFmtId: number; fontId: number; fillId: number; borderId: number; align?: { h?: string; v?: string; wrap?: boolean; indent?: number; rot?: number } }

const BORDER_CSS: Record<string, string> = {
  thin: '1px solid', hair: '1px dotted', dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dotted',
  medium: '2px solid', mediumDashed: '2px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed',
  thick: '3px solid', double: '3px double',
};

const SERIF = /times|georgia|cambria|garamond|serif|book antiqua|palatino/i;
const MONO = /courier|consolas|mono/i;
export function cssFontFamily(name: string | undefined): string | undefined {
  if (!name) return undefined;
  const safe = name.replace(/["\\;{}<>]/g, ''); // never let document text break out of the CSS value
  const generic = SERIF.test(safe) ? 'serif' : MONO.test(safe) ? 'monospace' : 'sans-serif';
  const metricCompatible = /calibri/i.test(safe) ? ', "Carlito"' : /cambria/i.test(safe) ? ', "Caladea"' : '';
  return `"${safe}"${metricCompatible}, ${generic}`;
}

export function parseStyles(xml: string | undefined, theme: string[]): { styles: CellStyle[]; defaultFont: { family: string; sizePt: number } } {
  const fonts: RawFont[] = [];
  const fills: RawFill[] = [];
  const borders: RawBorder[] = [];
  const xfs: RawXf[] = [];
  const numFmts = new Map<number, string>();
  const indexed: string[] = [];

  if (xml) {
    let section = '';
    let font: RawFont | null = null;
    let fill: RawFill | null = null;
    let border: RawBorder | null = null;
    let edge: keyof RawBorder | null = null;
    let colorSlot: 'fg' | 'bg' | 'gradient' | null = null;
    let xf: RawXf | null = null;
    const readColor = (a: string): RawColor => ({
      rgb: attr(a, 'rgb'),
      theme: numAttr(a, 'theme'),
      tint: numAttr(a, 'tint'),
      indexed: numAttr(a, 'indexed'),
      auto: boolAttr(a, 'auto'),
    });

    for (const t of tags(xml)) {
      const n = t.name;
      if (['numFmts', 'fonts', 'fills', 'borders', 'cellXfs', 'cellStyleXfs', 'indexedColors', 'dxfs', 'cellStyles', 'colors', 'extLst', 'tableStyles'].includes(n)) {
        section = t.closing || t.selfClosing ? '' : n;
        continue;
      }
      switch (section) {
        case 'numFmts':
          if (n === 'numFmt' && !t.closing) {
            const id = numAttr(t.attrs, 'numFmtId');
            const code = attr(t.attrs, 'formatCode');
            if (id !== undefined && code !== undefined) numFmts.set(id, code);
          }
          break;
        case 'indexedColors':
          if (n === 'rgbColor' && !t.closing) {
            const rgb = attr(t.attrs, 'rgb');
            if (rgb) indexed.push(rgb.length === 8 ? rgb.slice(2) : rgb);
          }
          break;
        case 'fonts':
          if (n === 'font') {
            if (t.closing) { if (font) fonts.push(font); font = null; }
            else if (t.selfClosing) fonts.push({});
            else font = {};
          } else if (font && !t.closing) {
            const val = attr(t.attrs, 'val');
            if (n === 'b') font.b = val === undefined || val === '1' || val === 'true';
            else if (n === 'i') font.i = val === undefined || val === '1' || val === 'true';
            else if (n === 'u') font.u = val !== 'none';
            else if (n === 'strike') font.strike = val === undefined || val === '1' || val === 'true';
            else if (n === 'sz') font.sz = Number(val) || undefined;
            else if (n === 'name' || n === 'rFont') font.name = val;
            else if (n === 'color') font.color = readColor(t.attrs);
          }
          break;
        case 'fills':
          if (n === 'fill') {
            if (t.closing) { if (fill) fills.push(fill); fill = null; }
            else if (t.selfClosing) fills.push({});
            else fill = {};
          } else if (fill && !t.closing) {
            if (n === 'patternFill') fill.pattern = attr(t.attrs, 'patternType') ?? (t.selfClosing ? 'none' : 'solid');
            else if (n === 'fgColor') fill.fg = readColor(t.attrs);
            else if (n === 'bgColor') fill.bg = readColor(t.attrs);
            else if (n === 'gradientFill') colorSlot = 'gradient';
            else if (n === 'color' && colorSlot === 'gradient' && !fill.gradient) fill.gradient = readColor(t.attrs);
          } else if (n === 'gradientFill' && t.closing) colorSlot = null;
          break;
        case 'borders':
          if (n === 'border') {
            if (t.closing) { if (border) borders.push(border); border = null; }
            else if (t.selfClosing) borders.push({});
            else border = {};
          } else if (border) {
            if (n === 'left' || n === 'right' || n === 'top' || n === 'bottom' || n === 'start' || n === 'end') {
              const key = (n === 'start' ? 'left' : n === 'end' ? 'right' : n) as keyof RawBorder;
              if (t.closing) edge = null;
              else {
                const style = attr(t.attrs, 'style');
                if (style && style !== 'none') border[key] = { style };
                edge = t.selfClosing ? null : key;
              }
            } else if (n === 'color' && edge && !t.closing && border[edge]) {
              border[edge]!.color = readColor(t.attrs);
            }
          }
          break;
        case 'cellXfs':
          if (n === 'xf') {
            if (t.closing) { if (xf) xfs.push(xf); xf = null; }
            else {
              const x: RawXf = {
                numFmtId: numAttr(t.attrs, 'numFmtId') ?? 0,
                fontId: numAttr(t.attrs, 'fontId') ?? 0,
                fillId: numAttr(t.attrs, 'fillId') ?? 0,
                borderId: numAttr(t.attrs, 'borderId') ?? 0,
              };
              if (t.selfClosing) xfs.push(x);
              else xf = x;
            }
          } else if (n === 'alignment' && xf && !t.closing) {
            xf.align = {
              h: attr(t.attrs, 'horizontal'),
              v: attr(t.attrs, 'vertical'),
              wrap: boolAttr(t.attrs, 'wrapText'),
              indent: numAttr(t.attrs, 'indent'),
              rot: numAttr(t.attrs, 'textRotation'),
            };
          }
          break;
      }
      void colorSlot;
    }
  }

  const ctx: ColorContext = { theme, indexed: indexed.length ? indexed : DEFAULT_INDEXED };
  const baseFont = fonts[0] ?? { sz: 11, name: 'Calibri' };
  const edgeCss = (e: Edge | undefined): BorderEdge | undefined => {
    if (!e?.style) return undefined;
    const css = Object.hasOwn(BORDER_CSS, e.style) ? BORDER_CSS[e.style] : '1px solid';
    return { css, color: resolveColor(e.color, ctx, '000000') ?? '#000000' };
  };

  if (xfs.length === 0) xfs.push({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 });
  const styles = xfs.map((x): CellStyle => {
    const f = fonts[x.fontId] ?? baseFont;
    const fl = fills[x.fillId];
    const b = borders[x.borderId];
    let fill: string | undefined;
    if (fl?.gradient) fill = resolveColor(fl.gradient, ctx);
    else if (fl?.pattern && fl.pattern !== 'none') {
      // Solid fills use fgColor. Patterned fills are approximated by their foreground colour.
      fill = resolveColor(fl.fg, ctx) ?? (fl.pattern === 'solid' ? undefined : resolveColor(fl.bg, ctx));
      if (fl.pattern === 'gray125' && !fl.fg) fill = undefined;
    }
    const color = resolveColor(f.color, ctx);
    return {
      fill,
      color: color && color !== '#000000' ? color : undefined,
      bold: f.b || undefined,
      italic: f.i || undefined,
      underline: f.u || undefined,
      strike: f.strike || undefined,
      fontSizePt: f.sz ?? baseFont.sz ?? 11,
      fontFamily: f.name && f.name !== baseFont.name ? cssFontFamily(f.name) : undefined,
      hAlign: x.align?.h && x.align.h !== 'general' ? x.align.h : undefined,
      vAlign: x.align?.v,
      wrap: x.align?.wrap || undefined,
      indent: x.align?.indent || undefined,
      rotation: x.align?.rot || undefined,
      borderTop: edgeCss(b?.top),
      borderRight: edgeCss(b?.right),
      borderBottom: edgeCss(b?.bottom),
      borderLeft: edgeCss(b?.left),
      numFmt: numFmts.get(x.numFmtId) ?? safeBuiltinFormat(x.numFmtId),
    };
  });
  return { styles, defaultFont: { family: cssFontFamily(baseFont.name ?? 'Calibri')!, sizePt: baseFont.sz ?? 11 } };
}

function safeBuiltinFormat(id: number): string {
  try {
    return getFormatFromId(id) || 'General';
  } catch {
    return 'General';
  }
}
