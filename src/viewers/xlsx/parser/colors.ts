/** SpreadsheetML colour resolution: rgb / theme+tint / indexed palette / auto. */

export const DEFAULT_INDEXED: string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

/** Office 2013+ default theme, used when the workbook has no theme part. */
export const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

export interface ColorContext {
  /** Theme colours in SpreadsheetML index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink */
  theme: string[];
  indexed: string[];
}

export interface RawColor {
  rgb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}

export function resolveColor(c: RawColor | undefined, ctx: ColorContext, autoColor?: string): string | undefined {
  if (!c) return undefined;
  let hex: string | undefined;
  if (c.rgb) hex = c.rgb.length === 8 ? c.rgb.slice(2) : c.rgb;
  else if (c.theme !== undefined) hex = ctx.theme[c.theme];
  else if (c.indexed !== undefined) {
    if (c.indexed === 64) hex = autoColor ?? '000000'; // system foreground
    else if (c.indexed === 65) hex = 'FFFFFF'; // system background
    else hex = ctx.indexed[c.indexed];
  } else if (c.auto) hex = autoColor;
  if (!hex || !/^[0-9a-fA-F]{6}$/.test(hex)) return undefined;
  if (c.tint) hex = applyTint(hex, c.tint);
  return `#${hex.toUpperCase()}`;
}

/** Excel tint: adjust HSL luminance towards black (tint<0) or white (tint>0). */
export function applyTint(hex: string, tint: number): string {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const hue2rgb = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let rr = l, gg = l, bb = l;
  if (s !== 0) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    rr = hue2rgb(p, q, h + 1 / 3);
    gg = hue2rgb(p, q, h);
    bb = hue2rgb(p, q, h - 1 / 3);
  }
  const to = (v: number) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0');
  return `${to(rr)}${to(gg)}${to(bb)}`;
}
