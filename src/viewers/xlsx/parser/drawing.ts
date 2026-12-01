import type { DrawingItem, AnchorPos } from './model.ts';
import { attr, numAttr, parseRels, tags, textAfter } from './xml.ts';
import { relsPathFor, resolvePartPath, type ZipReader } from './zip.ts';

const EMU_PER_PX = 9525;
const IMAGE_MIME: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
};
const MAX_MEDIA_BYTES = 40 * 1024 * 1024;

/** Parse a SpreadsheetML drawing part: pictures become images, chart frames become placeholders. */
export function parseDrawing(zip: ZipReader, drawingPart: string): { items: DrawingItem[]; media: { mime: string; data: ArrayBuffer }[] } {
  const xml = zip.readText(drawingPart);
  const items: DrawingItem[] = [];
  const media: { mime: string; data: ArrayBuffer }[] = [];
  if (!xml) return { items, media };
  const rels = parseRels(zip.readText(relsPathFor(drawingPart)));
  let mediaBytes = 0;

  type Cur = { kind?: DrawingItem['kind']; from?: AnchorPos; to?: AnchorPos; w?: number; h?: number; embed?: string; chartRel?: string; abs?: { x: number; y: number } };
  let cur: Cur | null = null;
  let pos: AnchorPos | null = null;
  let field: 'col' | 'row' | 'colOff' | 'rowOff' | null = null;
  let depth = 0; // nesting inside the anchor, so only the anchor's own <xdr:ext> is used

  for (const t of tags(xml)) {
    const n = t.name;
    if (n === 'twoCellAnchor' || n === 'oneCellAnchor' || n === 'absoluteAnchor') {
      if (!t.closing) { cur = {}; depth = 0; continue; }
      if (cur) items.push(...finish(cur));
      cur = null;
      continue;
    }
    if (!cur) continue;
    if (!t.closing && !t.selfClosing) depth++;
    if (t.closing) depth--;
    if (n === 'from' || n === 'to') {
      if (!t.closing) { pos = { row: 0, col: 0, dx: 0, dy: 0 }; cur[n] = pos; } else pos = null;
      continue;
    }
    if (pos && !t.closing && (n === 'col' || n === 'row' || n === 'colOff' || n === 'rowOff')) {
      field = n;
      const v = Number(textAfter(xml, t.end)) || 0;
      if (field === 'col') pos.col = v;
      else if (field === 'row') pos.row = v;
      else if (field === 'colOff') pos.dx = v / EMU_PER_PX;
      else pos.dy = v / EMU_PER_PX;
      continue;
    }
    if (n === 'ext' && !t.closing && depth <= 1 && cur.w === undefined) {
      cur.w = (numAttr(t.attrs, 'cx') ?? 0) / EMU_PER_PX;
      cur.h = (numAttr(t.attrs, 'cy') ?? 0) / EMU_PER_PX;
    } else if (n === 'pos' && !t.closing && depth <= 1) {
      cur.abs = { x: (numAttr(t.attrs, 'x') ?? 0) / EMU_PER_PX, y: (numAttr(t.attrs, 'y') ?? 0) / EMU_PER_PX };
    } else if (n === 'pic' && !t.closing) cur.kind ??= 'image';
    else if (n === 'blip' && !t.closing) cur.embed ??= attr(t.attrs, 'r:embed');
    else if (n === 'graphicData' && !t.closing && /chart/i.test(attr(t.attrs, 'uri') ?? '')) cur.kind = 'chart';
    else if (n === 'chart' && !t.closing && cur.kind === 'chart') cur.chartRel ??= attr(t.attrs, 'r:id');
    else if ((n === 'sp' || n === 'grpSp' || n === 'cxnSp' || n === 'graphicFrame') && !t.closing) cur.kind ??= 'shape';
  }

  function finish(c: Cur): DrawingItem[] {
    const from: AnchorPos = c.from ?? (c.abs ? { row: -1, col: -1, dx: c.abs.x, dy: c.abs.y } : { row: 0, col: 0, dx: 0, dy: 0 });
    const item: DrawingItem = { kind: c.kind ?? 'shape', from, to: c.to, widthPx: c.w, heightPx: c.h };
    if (item.kind === 'image' && c.embed) {
      const rel = rels.get(c.embed);
      if (rel && !rel.external) {
        const path = resolvePartPath(drawingPart, rel.target);
        const ext = path.split('.').pop()?.toLowerCase() ?? '';
        const mime = Object.hasOwn(IMAGE_MIME, ext) ? IMAGE_MIME[ext] : '';
        const declaredSize = mime ? zip.size(path) : 0;
        const withinBudget = Boolean(mime) && declaredSize <= MAX_MEDIA_BYTES - mediaBytes;
        const bytes = withinBudget ? zip.read(path) : undefined;
        if (bytes && mediaBytes + bytes.length <= MAX_MEDIA_BYTES) {
          mediaBytes += bytes.length;
          media.push({ mime, data: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer });
          item.mediaIndex = media.length - 1;
        } else {
          item.title = mime ? 'Image too large to preview' : `Unsupported image format (.${ext || '?'})`;
        }
      } else if (rel?.external) item.title = 'Linked external image (blocked)';
    }
    if (item.kind === 'chart' && c.chartRel) {
      const rel = rels.get(c.chartRel);
      if (rel) Object.assign(item, describeChart(zip.readText(resolvePartPath(drawingPart, rel.target))));
    }
    return [item];
  }

  return { items, media };
}

/** Pull the chart type and title out of a chart part for a meaningful placeholder. */
export function describeChart(xml: string | undefined): { chartType?: string; title?: string } {
  if (!xml) return {};
  let chartType: string | undefined;
  let title = '';
  let inTitle = 0;
  let titleDone = false;
  let inPlot = false;
  for (const t of tags(xml)) {
    if (t.name === 'plotArea') inPlot = !t.closing;
    if (inPlot && !t.closing && !chartType && /^(bar|bar3D|line|line3D|pie|pie3D|doughnut|area|area3D|scatter|radar|bubble|stock|surface|surface3D|ofPie)Chart$/.test(t.name)) {
      chartType = t.name.replace(/Chart$/, '');
    }
    if (t.name === 'title' && !titleDone) {
      if (t.closing) { inTitle--; if (inTitle === 0) titleDone = true; } else if (!t.selfClosing) inTitle++;
    }
    if (inTitle > 0 && t.name === 't' && !t.closing && !t.selfClosing) title += textAfter(xml, t.end);
  }
  return { chartType, title: title || undefined };
}
