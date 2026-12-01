import { useEffect, useRef } from 'react';
import type { ViewerProps } from '../../core/types.ts';
import { useZoom } from '../../hooks/useZoom.ts';
import { Toolbar, ZoomControls } from '../../components/Toolbar.tsx';
import { SheetGrid } from './SheetGrid.tsx';
import { useWorkbook } from './useWorkbook.ts';

export default function XlsxViewer({ doc, onReady, onError }: ViewerProps) {
  const wb = useWorkbook(doc.file);
  const zoom = useZoom(1);
  const t0 = useRef(0);
  const reported = useRef(false);

  useEffect(() => {
    t0.current = performance.now();
  }, [doc.file]);

  useEffect(() => {
    if (wb.error) onError(wb.error);
  }, [wb.error, onError]);

  // Report "ready" after the first sheet has actually been painted.
  useEffect(() => {
    if (reported.current || !wb.info || !wb.sheet) return;
    reported.current = true;
    const info = wb.info;
    const sheet = wb.sheet;
    requestAnimationFrame(() =>
      requestAnimationFrame(() => {
        const visible = info.sheets.filter((s) => s.state === 'visible').length;
        const hidden = info.sheets.length - visible;
        onReady({
          renderMs: performance.now() - t0.current,
          summary: `${info.sheets.length} sheet${info.sheets.length === 1 ? '' : 's'}${hidden ? ` (${hidden} hidden)` : ''}`,
          notes: [`First sheet: ${sheet.cellCount.toLocaleString()} cells parsed in ${Math.round(sheet.parseMs)} ms (worker)`],
        });
      }),
    );
  }, [wb.info, wb.sheet, onReady]);

  const sheet = wb.sheet;
  const charts = sheet?.drawings.filter((d) => d.kind === 'chart').length ?? 0;
  const shapes = sheet?.drawings.filter((d) => d.kind === 'shape').length ?? 0;
  const formulasNoCache = sheet ? countFormulaOnly(sheet.type) : 0;

  return (
    <div className="viewer xlsx-viewer" data-testid="xlsx-viewer">
      <Toolbar label="Spreadsheet tools">
        <ZoomControls api={zoom} />
        <div className="toolbar-info" data-testid="sheet-info">
          {sheet && (
            <>
              <span>{sheet.cellCount.toLocaleString()} cells</span>
              {sheet.merges.length > 0 && <span>{sheet.merges.length.toLocaleString()} merged ranges</span>}
              {(sheet.frozenRows > 0 || sheet.frozenCols > 0) && <span>Frozen panes</span>}
            </>
          )}
        </div>
      </Toolbar>
      {sheet && (charts > 0 || shapes > 0 || sheet.truncated || formulasNoCache > 0) && (
        <div className="notice-bar" data-testid="sheet-notices">
          {charts > 0 && <span>{charts} chart{charts > 1 ? 's' : ''} shown as placeholder{charts > 1 ? 's' : ''} (chart rendering not supported client-side).</span>}
          {shapes > 0 && <span>{shapes} drawing shape{shapes > 1 ? 's' : ''} not rendered.</span>}
          {formulasNoCache > 0 && <span>{formulasNoCache} formula cell{formulasNoCache > 1 ? 's have' : ' has'} no saved result; formula text is shown.</span>}
          {sheet.truncated && <span className="warn">Sheet truncated after {sheet.cellCount.toLocaleString()} cells (safety limit).</span>}
        </div>
      )}
      <div className="xlsx-body">
        {wb.info && sheet && <SheetGrid key={sheet.index} sheet={sheet} info={wb.info} zoom={zoom.zoom} />}
        {(wb.loadingSheet || !sheet) && !wb.error && (
          <div className="inline-loading" data-testid="sheet-loading">
            <div className="spinner" />
            <span>
              {wb.progress?.phase === 'open' ? 'Reading workbook' : 'Reading worksheet'}
              {wb.progress && wb.progress.fraction > 0 ? ` ${Math.round(wb.progress.fraction * 100)}%` : '…'}
            </span>
          </div>
        )}
      </div>
      {wb.info && (
        <nav className="sheet-tabs" aria-label="Worksheets" data-testid="sheet-tabs">
          {wb.info.sheets.map((s, i) => (
            <button
              key={i}
              type="button"
              role="tab"
              aria-selected={i === wb.activeIndex}
              className={`sheet-tab${i === wb.activeIndex ? ' active' : ''}${s.state !== 'visible' ? ' hidden-sheet' : ''}`}
              style={s.tabColor ? { borderBottomColor: s.tabColor } : undefined}
              onClick={() => wb.selectSheet(i)}
              title={s.state !== 'visible' ? `${s.name} (hidden in Excel)` : s.kind === 'chartsheet' ? `${s.name} (chart sheet)` : s.name}
            >
              {s.name}
              {s.state !== 'visible' && <small>hidden</small>}
            </button>
          ))}
        </nav>
      )}
    </div>
  );
}

function countFormulaOnly(types: Uint8Array): number {
  let n = 0;
  for (let i = 0; i < types.length; i++) if (types[i] === 6) n++;
  return n;
}
