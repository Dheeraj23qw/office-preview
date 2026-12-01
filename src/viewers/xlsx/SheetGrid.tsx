import { useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { formatCell, type DisplayValue } from './format.ts';
import { CellType, type CellStyle, type Merge, type SheetModel, type WorkbookInfo } from './parser/model.ts';

interface Props {
  sheet: SheetModel;
  info: WorkbookInfo;
  zoom: number;
}

const HEADER_H = 22;
const OVERSCAN_PX = 200;
const sheetFormatCache = new WeakMap<SheetModel, Map<number, DisplayValue>>();

function getDisplayValue(sheet: SheetModel, i: number, info: WorkbookInfo): DisplayValue {
  let map = sheetFormatCache.get(sheet);
  if (!map) {
    map = new Map();
    sheetFormatCache.set(sheet, map);
  }
  let d = map.get(i);
  if (!d) {
    d = formatCell(sheet, i, info.styles, info.sharedStrings, info.date1904);
    if (map.size > 50_000) map.clear();
    map.set(i, d);
  }
  return d;
}

/** Column letters: 0 -> A, 26 -> AA */
function colName(c: number): string {
  let s = '';
  for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

/** Largest i with prefix[i] <= x (prefix is non-decreasing, length n+1). */
function indexAt(prefix: Float64Array, x: number): number {
  let lo = 0, hi = prefix.length - 2;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (prefix[mid] <= x) lo = mid;
    else hi = mid - 1;
  }
  return Math.max(0, lo);
}

/**
 * Virtualised worksheet renderer. Only cells intersecting the viewport (plus overscan)
 * exist in the DOM, so a 300k-row sheet renders the same ~600 elements as a tiny one.
 * Layout: body layer + sticky layers for column header/frozen rows (top), row header/
 * frozen columns (left) and the corner.
 */
export function SheetGrid({ sheet, info, zoom }: Props) {
  const scroller = useRef<HTMLDivElement>(null);
  const [vp, setVp] = useState({ top: 0, left: 0, width: 1200, height: 800 });
  const z = zoom;

  // ---- geometry (unzoomed px) ----
  const geo = useMemo(() => {
    const colW = new Float64Array(sheet.colCount).fill(sheet.defaultColWidthPx);
    for (const r of sheet.colRanges) for (let c = Math.max(0, r.min); c <= Math.min(r.max, sheet.colCount - 1); c++) colW[c] = r.widthPx;
    const colLeft = new Float64Array(sheet.colCount + 1);
    for (let c = 0; c < sheet.colCount; c++) colLeft[c + 1] = colLeft[c] + colW[c];
    const rowH = new Float64Array(sheet.rowCount).fill(sheet.defaultRowHeightPx);
    for (let i = 0; i < sheet.rowHeightIdx.length; i++) rowH[sheet.rowHeightIdx[i]] = sheet.rowHeightPx[i];
    const rowTop = new Float64Array(sheet.rowCount + 1);
    for (let r = 0; r < sheet.rowCount; r++) rowTop[r + 1] = rowTop[r] + rowH[r];
    const rowHeaderW = Math.max(36, String(sheet.rowCount).length * 8 + 14);
    // Bucket merges by 64-row blocks for fast "which merges touch these rows" queries.
    const mergeBuckets = new Map<number, Merge[]>();
    for (const m of sheet.merges) {
      for (let b = m.r1 >> 6; b <= m.r2 >> 6; b++) {
        let list = mergeBuckets.get(b);
        if (!list) mergeBuckets.set(b, (list = []));
        list.push(m);
        if (b - (m.r1 >> 6) > 2000) break; // absurdly tall merge: cap bucket fan-out
      }
    }
    return { colLeft, rowTop, rowHeaderW, mergeBuckets };
  }, [sheet]);

  // ---- media blob URLs (revoked when the sheet changes or the viewer unmounts) ----
  const mediaUrls = useMemo(
    () => sheet.media.map((m) => URL.createObjectURL(new Blob([m.data], { type: m.mime }))),
    [sheet],
  );
  useEffect(() => () => mediaUrls.forEach((u) => URL.revokeObjectURL(u)), [mediaUrls]);

  // ---- viewport tracking ----
  useLayoutEffect(() => {
    const el = scroller.current;
    if (!el) return;
    let raf = 0;
    const update = () => {
      raf = 0;
      setVp({ top: el.scrollTop, left: el.scrollLeft, width: el.clientWidth, height: el.clientHeight });
    };
    const onScroll = () => { if (!raf) raf = requestAnimationFrame(update); };
    const ro = new ResizeObserver(onScroll);
    ro.observe(el);
    el.addEventListener('scroll', onScroll, { passive: true });
    update();
    return () => { el.removeEventListener('scroll', onScroll); ro.disconnect(); if (raf) cancelAnimationFrame(raf); };
  }, []);
  useLayoutEffect(() => { scroller.current?.scrollTo(0, 0); }, [sheet]);

  const { colLeft, rowTop, rowHeaderW, mergeBuckets } = geo;
  const fr = sheet.frozenRows, fc = sheet.frozenCols;
  const frozenH = rowTop[fr], frozenW = colLeft[fc];
  const totalW = rowHeaderW + colLeft[sheet.colCount] * z;
  const totalH = HEADER_H + rowTop[sheet.rowCount] * z;

  // Visible (scrollable) ranges in sheet coordinates.
  const yTop = vp.top / z + frozenH - OVERSCAN_PX / z;
  const yBot = (vp.top + vp.height - HEADER_H) / z + OVERSCAN_PX / z;
  const xLeft = vp.left / z + frozenW - OVERSCAN_PX / z;
  const xRight = (vp.left + vp.width - rowHeaderW) / z + OVERSCAN_PX / z;
  const r0 = Math.max(fr, indexAt(rowTop, Math.max(0, yTop)));
  const r1 = Math.min(sheet.rowCount - 1, indexAt(rowTop, Math.max(0, yBot)));
  const c0 = Math.max(fc, indexAt(colLeft, Math.max(0, xLeft)));
  const c1 = Math.min(sheet.colCount - 1, indexAt(colLeft, Math.max(0, xRight)));

  // Formatting is lazy: a cell is formatted the first time it scrolls into view.
  const display = (i: number) => getDisplayValue(sheet, i, info);

  const cellIndex = (r: number, c: number): number => {
    let lo = sheet.rowPtr[r], hi = sheet.rowPtr[r + 1] - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const v = sheet.col[mid];
      if (v === c) return mid;
      if (v < c) lo = mid + 1;
      else hi = mid - 1;
    }
    return -1;
  };

  const mergesIn = (ra: number, rb: number, ca: number, cb: number): Merge[] => {
    const out = new Set<Merge>();
    for (let b = ra >> 6; b <= rb >> 6; b++) for (const m of mergeBuckets.get(b) ?? []) if (m.r2 >= ra && m.r1 <= rb && m.c2 >= ca && m.c1 <= cb) out.add(m);
    return [...out];
  };

  /** Render cells + merged blocks + gridlines for a rectangular region of the sheet. */
  const renderRegion = (ra: number, rb: number, ca: number, cb: number, key: string): ReactNode[] => {
    const nodes: ReactNode[] = [];
    if (ra > rb || ca > cb) return nodes;
    const merges = mergesIn(ra, rb, ca, cb);
    const covered = (r: number, c: number) => merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);

    if (sheet.showGridLines) {
      const x0 = colLeft[ca] * z, x1 = colLeft[cb + 1] * z, y0 = rowTop[ra] * z, y1 = rowTop[rb + 1] * z;
      for (let r = ra; r <= rb; r++) {
        nodes.push(<div key={`${key}h${r}`} className="xg-line h" style={{ left: rowHeaderW + x0, top: HEADER_H + rowTop[r + 1] * z - 1, width: x1 - x0 }} />);
      }
      for (let c = ca; c <= cb; c++) {
        nodes.push(<div key={`${key}v${c}`} className="xg-line v" style={{ left: rowHeaderW + colLeft[c + 1] * z - 1, top: HEADER_H + y0, height: y1 - y0 }} />);
      }
    }
    for (let r = ra; r <= rb; r++) {
      const end = sheet.rowPtr[r + 1];
      for (let i = sheet.rowPtr[r]; i < end; i++) {
        const c = sheet.col[i];
        if (c < ca) continue;
        if (c > cb) break;
        if (merges.length && covered(r, c)) continue;
        nodes.push(renderCell(i, r, c, r, c, `${key}c${i}`, end));
      }
    }
    for (const m of merges) {
      const i = cellIndex(m.r1, m.c1);
      nodes.push(renderCell(i, m.r1, m.c1, Math.min(m.r2, sheet.rowCount - 1), Math.min(m.c2, sheet.colCount - 1), `${key}m${m.r1}_${m.c1}`, -1, true));
    }
    return nodes;
  };

  const renderCell = (i: number, r: number, c: number, r2: number, c2: number, key: string, rowEnd: number, merged = false): ReactNode => {
    const st: CellStyle | undefined = i >= 0 ? info.styles[sheet.style[i]] : undefined;
    const d: DisplayValue = i >= 0 ? display(i) : { text: '', align: 'left' };
    const left = rowHeaderW + colLeft[c] * z;
    const top = HEADER_H + rowTop[r] * z;
    const width = (colLeft[c2 + 1] - colLeft[c]) * z;
    const height = (rowTop[r2 + 1] - rowTop[r]) * z;
    if ((width <= 0 || height <= 0) && !merged) return null;
    const hAlign = st?.hAlign ?? d.align;
    // Left-aligned, non-wrapping text spills into empty neighbours like in Excel.
    let spill = 0;
    if (!merged && d.text && !st?.wrap && hAlign === 'left' && sheet.type[i] !== CellType.Number && rowEnd > 0) {
      let next = c + 1;
      for (let j = i + 1; j < rowEnd; j++) {
        if (sheet.type[j] !== CellType.Empty) { next = sheet.col[j]; break; }
        next = sheet.colCount;
      }
      if (i + 1 >= rowEnd) next = sheet.colCount;
      spill = Math.min(2000 * z, Math.max(0, (colLeft[Math.min(next, sheet.colCount)] - colLeft[c + 1]) * z));
    }
    const style: CSSProperties = {
      left, top, width, height,
      background: st?.fill ?? (merged ? '#fff' : undefined),
      color: d.color ?? st?.color,
      fontWeight: st?.bold ? 700 : undefined,
      fontStyle: st?.italic ? 'italic' : undefined,
      textDecoration: [st?.underline && 'underline', st?.strike && 'line-through'].filter(Boolean).join(' ') || undefined,
      fontSize: ((st?.fontSizePt ?? info.defaultFont.sizePt) * 96) / 72 * z,
      fontFamily: st?.fontFamily,
      justifyContent: hAlign === 'center' || hAlign === 'centerContinuous' ? 'center' : hAlign === 'right' ? 'flex-end' : 'flex-start',
      alignItems: st?.vAlign === 'top' ? 'flex-start' : st?.vAlign === 'center' ? 'center' : 'flex-end',
      textAlign: hAlign === 'center' ? 'center' : hAlign === 'right' ? 'right' : hAlign === 'justify' ? 'justify' : 'left',
      whiteSpace: st?.wrap ? 'pre-wrap' : 'pre',
      paddingLeft: st?.indent ? st.indent * 9 * z : undefined,
      borderTop: st?.borderTop ? `${st.borderTop.css} ${st.borderTop.color}` : undefined,
      borderRight: st?.borderRight ? `${st.borderRight.css} ${st.borderRight.color}` : undefined,
      borderBottom: st?.borderBottom ? `${st.borderBottom.css} ${st.borderBottom.color}` : undefined,
      borderLeft: st?.borderLeft ? `${st.borderLeft.css} ${st.borderLeft.color}` : undefined,
      overflow: spill > 0 ? 'visible' : 'hidden',
      zIndex: spill > 0 ? 1 : undefined,
    };
    return (
      <div key={key} className={`xg-cell${d.isFormula ? ' formula' : ''}`} style={style} title={d.isFormula ? `${d.text}\n(formula result not stored in file)` : d.text.length > 20 ? d.text : undefined}>
        {/* Text is rendered as a React text node: document content can never become HTML. */}
        <span style={spill > 0 ? { maxWidth: width + spill, overflow: 'hidden', flexShrink: 0 } : undefined}>{d.text}</span>
      </div>
    );
  };

  const colHeaders = (ca: number, cb: number) => {
    const out: ReactNode[] = [];
    for (let c = ca; c <= cb; c++) {
      const w = (colLeft[c + 1] - colLeft[c]) * z;
      if (w > 0) out.push(<div key={`ch${c}`} className="xg-colhdr" style={{ left: rowHeaderW + colLeft[c] * z, width: w }}>{colName(c)}</div>);
    }
    return out;
  };
  const rowHeaders = (ra: number, rb: number) => {
    const out: ReactNode[] = [];
    for (let r = ra; r <= rb; r++) {
      const h = (rowTop[r + 1] - rowTop[r]) * z;
      if (h > 0) out.push(<div key={`rh${r}`} className="xg-rowhdr" style={{ top: HEADER_H + rowTop[r] * z, height: h, width: rowHeaderW, fontSize: Math.min(12, Math.max(8, 11 * z)) }}>{r + 1}</div>);
    }
    return out;
  };

  const drawings = sheet.drawings.map((d, k) => {
    const x = d.from.row < 0 ? d.from.dx : colLeft[Math.min(d.from.col, sheet.colCount)] + d.from.dx;
    const y = d.from.row < 0 ? d.from.dy : rowTop[Math.min(d.from.row, sheet.rowCount)] + d.from.dy;
    const w = d.to ? colLeft[Math.min(d.to.col, sheet.colCount)] + d.to.dx - x : d.widthPx ?? 200;
    const h = d.to ? rowTop[Math.min(d.to.row, sheet.rowCount)] + d.to.dy - y : d.heightPx ?? 120;
    const style: CSSProperties = { left: rowHeaderW + x * z, top: HEADER_H + y * z, width: Math.max(8, w * z), height: Math.max(8, h * z) };
    if (d.kind === 'image' && d.mediaIndex !== undefined && mediaUrls[d.mediaIndex]) {
      return <img key={`d${k}`} className="xg-drawing" style={style} src={mediaUrls[d.mediaIndex]} alt="" draggable={false} />;
    }
    if (d.kind === 'shape') return null;
    return (
      <div key={`d${k}`} className="xg-drawing placeholder" style={style}>
        <strong>{d.kind === 'chart' ? `${d.chartType ? d.chartType[0].toUpperCase() + d.chartType.slice(1) + ' chart' : 'Chart'}` : 'Image'}</strong>
        {d.title && <span>{d.title}</span>}
        {d.kind === 'chart' && <em>Charts are not rendered in the client-side preview</em>}
      </div>
    );
  });

  const vr0 = indexAt(rowTop, Math.max(0, (vp.top - OVERSCAN_PX) / z));
  const vc0 = indexAt(colLeft, Math.max(0, (vp.left - OVERSCAN_PX) / z));

  return (
    <div ref={scroller} className="xg-scroller" tabIndex={0} aria-label="Worksheet" data-testid="sheet-grid">
      <div className="xg-sizer" style={{ width: totalW, height: totalH }}>
        {/* Sticky top: column header + frozen rows (scroll horizontally only) */}
        <div className="xg-sticky-top">
          {fr > 0 && <div className="xg-frozen-bg" style={{ left: rowHeaderW + frozenW * z, top: HEADER_H, width: Math.max(0, totalW - rowHeaderW - frozenW * z), height: frozenH * z }} />}
          {renderRegion(0, fr - 1, c0, c1, 't')}
          <div className="xg-colhdr-bg" style={{ width: totalW }} />
          {colHeaders(Math.max(fc, vc0), c1)}
        </div>
        {/* Sticky left: row header + frozen columns (scroll vertically only) */}
        <div className="xg-sticky-left">
          {fc > 0 && <div className="xg-frozen-bg" style={{ left: rowHeaderW, top: HEADER_H + frozenH * z, width: frozenW * z, height: Math.max(0, totalH - HEADER_H - frozenH * z) }} />}
          {renderRegion(r0, r1, 0, fc - 1, 'l')}
          <div className="xg-rowhdr-bg" style={{ width: rowHeaderW, height: totalH }} />
          {rowHeaders(Math.max(fr, vr0), r1)}
        </div>
        {/* Corner: frozen intersection + header corner (never scrolls) */}
        <div className="xg-corner">
          {fr > 0 && fc > 0 && <div className="xg-frozen-bg" style={{ left: rowHeaderW, top: HEADER_H, width: frozenW * z, height: frozenH * z }} />}
          {renderRegion(0, fr - 1, 0, fc - 1, 'x')}
          {colHeaders(0, fc - 1)}
          {rowHeaders(0, fr - 1)}
          <div className="xg-corner-cell" style={{ width: rowHeaderW, height: HEADER_H }} />
          {(fr > 0 || fc > 0) && (
            <>
              {fr > 0 && <div className="xg-freeze-line h" style={{ top: HEADER_H + frozenH * z - 1, width: vp.width }} />}
              {fc > 0 && <div className="xg-freeze-line v" style={{ left: rowHeaderW + frozenW * z - 1, height: vp.height }} />}
            </>
          )}
        </div>
        <div className="xg-body">
          {renderRegion(r0, r1, c0, c1, 'b')}
          {drawings}
        </div>
      </div>
    </div>
  );
}
