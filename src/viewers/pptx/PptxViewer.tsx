import { useCallback, useEffect, useRef, useState } from 'react';
import { PptxViewer as PV, RECOMMENDED_ZIP_LIMITS, type PptxViewer as Engine } from '@aiden0z/pptx-renderer';
import type { ViewerProps } from '../../core/types.ts';
import { sanitizeRenderedDom } from '../../core/sanitize.ts';
import { useFullscreen } from '../../hooks/useFullscreen.ts';
import { Toolbar, ToolbarGroup, ToolButton } from '../../components/Toolbar.tsx';
import { IconExpand, IconFit, IconLeft, IconMinus, IconPlus, IconRight, IconShrink, IconThumbs } from '../../components/Icons.tsx';
import { Thumbnail } from './Thumbnail.tsx';

const ZOOM_STEPS = [25, 33, 50, 67, 75, 90, 100, 110, 125, 150, 175, 200, 250, 300, 400];

/**
 * PPTX via @aiden0z/pptx-renderer (Apache-2.0): HTML/SVG slide rendering with charts,
 * ZIP-bomb limits and an external-media block switch. Loaded lazily.
 */
export default function PptxViewer({ doc, onReady, onError }: ViewerProps) {
  const stageHost = useRef<HTMLDivElement>(null);
  const frame = useRef<HTMLDivElement>(null);
  const [engine, setEngine] = useState<Engine | null>(null);
  const [count, setCount] = useState(0);
  const [index, setIndex] = useState(0);
  const [fit, setFit] = useState(true);
  const [zoom, setZoomPct] = useState(100);
  const [showThumbs, setShowThumbs] = useState(() => window.innerWidth > 760);
  const fs = useFullscreen(frame);

  useEffect(() => {
    const hostEl = stageHost.current;
    if (!hostEl) return;
    const t0 = performance.now();
    const abort = new AbortController();
    const stage = document.createElement('div');
    stage.className = 'pptx-stage-inner';
    hostEl.appendChild(stage);
    let viewer: Engine | null = null;

    (async () => {
      try {
        if (abort.signal.aborted) return;
        viewer = new PV(stage, {
          fitMode: 'contain',
          zipLimits: RECOMMENDED_ZIP_LIMITS,
          externalMedia: 'block', // never fetch linked images/video from the network
          lazyMedia: true,
          lazySlides: true,
          pdfjs: false, // no EMF->PDF fallback: avoids loading PDF.js and its blob workers
          onSlideChange: (i) => setIndex(i),
          onSlideRendered: (_i, el) => sanitizeRenderedDom(el),
        });
        await viewer.open(doc.data, { renderMode: 'slide', signal: abort.signal });
        if (abort.signal.aborted) return;
        sanitizeRenderedDom(stage);
        setEngine(viewer);
        setCount(viewer.slideCount);
        requestAnimationFrame(() =>
          requestAnimationFrame(() => {
            if (abort.signal.aborted || !viewer) return;
            onReady({
              renderMs: performance.now() - t0,
              summary: `${viewer.slideCount} slide${viewer.slideCount === 1 ? '' : 's'}`,
              notes: [`Slide size ${Math.round(viewer.slideWidth)}x${Math.round(viewer.slideHeight)} px`],
            });
          }),
        );
      } catch (err) {
        if (!abort.signal.aborted) onError(err);
      }
    })();

    return () => {
      abort.abort();
      viewer?.destroy(); // revokes the engine's blob URLs, disposes charts and observers
      stage.remove();
      setEngine(null);
    };
  }, [doc, onReady, onError]);

  const go = useCallback(
    (i: number) => {
      if (!engine || !count) return;
      const next = Math.max(0, Math.min(count - 1, i));
      void engine.goToSlide(next).then(() => stageHost.current && sanitizeRenderedDom(stageHost.current));
      setIndex(next);
    },
    [engine, count],
  );

  // Keyboard navigation (also works in fullscreen).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!frame.current || frame.current.offsetParent === null) return;
      const tag = (e.target as HTMLElement)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || e.altKey || e.ctrlKey || e.metaKey) return;
      const map: Record<string, number> = { ArrowRight: 1, ArrowDown: 1, PageDown: 1, ' ': 1, ArrowLeft: -1, ArrowUp: -1, PageUp: -1 };
      if (e.key in map) { e.preventDefault(); go(index + map[e.key]); }
      else if (e.key === 'Home') { e.preventDefault(); go(0); }
      else if (e.key === 'End') { e.preventDefault(); go(count - 1); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [go, index, count]);

  // Zoom / fit
  const applyFit = useCallback(async () => {
    if (!engine) return;
    setFit(true);
    await engine.setFitMode('contain');
  }, [engine]);
  const stepZoom = async (dir: 1 | -1) => {
    if (!engine) return;
    const base = fit ? currentFitPercent(engine, stageHost.current) : zoom;
    const next = dir > 0 ? ZOOM_STEPS.find((s) => s > base + 1) ?? 400 : [...ZOOM_STEPS].reverse().find((s) => s < base - 1) ?? 25;
    setFit(false);
    setZoomPct(next);
    await engine.setFitMode('none');
    await engine.setZoom(next);
  };
  // Re-fit when the stage changes size (fullscreen, window resize, thumbnail panel toggle).
  useEffect(() => {
    if (!engine || !fit || !stageHost.current) return;
    let raf = 0;
    const ro = new ResizeObserver((entries) => {
      const rect = entries[0]?.contentRect;
      if (!rect || rect.width === 0 || rect.height === 0) return;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => void engine.setFitMode('contain'));
    });
    ro.observe(stageHost.current);
    return () => { ro.disconnect(); cancelAnimationFrame(raf); };
  }, [engine, fit, fs.active, showThumbs]);

  return (
    <div className="viewer pptx-viewer" data-testid="pptx-viewer">
      <Toolbar label="Presentation tools">
        <ToolbarGroup>
          <ToolButton label="Toggle slide thumbnails" onClick={() => setShowThumbs((v) => !v)} active={showThumbs} testId="toggle-thumbs">
            <IconThumbs />
          </ToolButton>
        </ToolbarGroup>
        <ToolbarGroup>
          <ToolButton label="Previous slide" onClick={() => go(index - 1)} disabled={!engine || index <= 0} testId="prev-slide">
            <IconLeft />
          </ToolButton>
          <span className="counter" data-testid="slide-counter">
            Slide {count ? index + 1 : 0} / {count}
          </span>
          <ToolButton label="Next slide" onClick={() => go(index + 1)} disabled={!engine || index >= count - 1} testId="next-slide">
            <IconRight />
          </ToolButton>
        </ToolbarGroup>
        <ToolbarGroup>
          <ToolButton label="Zoom out" onClick={() => void stepZoom(-1)} disabled={!engine || (!fit && zoom <= 25)} testId="zoom-out">
            <IconMinus />
          </ToolButton>
          <span className="zoom-value static" data-testid="zoom-value">{fit ? 'Fit' : `${zoom}%`}</span>
          <ToolButton label="Zoom in" onClick={() => void stepZoom(1)} disabled={!engine || (!fit && zoom >= 400)} testId="zoom-in">
            <IconPlus />
          </ToolButton>
          <ToolButton label="Fit slide to window" onClick={() => void applyFit()} active={fit} disabled={!engine} testId="fit">
            <IconFit />
          </ToolButton>
          {fs.supported && (
            <ToolButton label={fs.active ? 'Exit full screen' : 'Full screen'} onClick={() => void fs.toggle()} disabled={!engine} testId="fullscreen">
              {fs.active ? <IconShrink /> : <IconExpand />}
            </ToolButton>
          )}
        </ToolbarGroup>
      </Toolbar>
      <div className="pptx-body">
        {showThumbs && engine && (
          <aside className="thumbs" aria-label="Slides" data-testid="thumbnails">
            {Array.from({ length: count }, (_, i) => (
              <Thumbnail key={i} engine={engine} index={i} active={i === index} onSelect={go} aspect={engine.slideHeight / engine.slideWidth} />
            ))}
          </aside>
        )}
        <div className={`pptx-frame${fs.active ? ' fullscreen' : ''}`} ref={frame}>
          <div className={`pptx-stage${fit ? ' fit' : ''}`} ref={stageHost} data-testid="slide-stage" />
          {fs.active && (
            <div className="fs-nav">
              <button type="button" onClick={() => go(index - 1)} aria-label="Previous slide"><IconLeft size={20} /></button>
              <span>{index + 1} / {count}</span>
              <button type="button" onClick={() => go(index + 1)} aria-label="Next slide"><IconRight size={20} /></button>
              <button type="button" onClick={() => void fs.toggle()} aria-label="Exit full screen"><IconShrink size={20} /></button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function currentFitPercent(engine: Engine, host: HTMLElement | null): number {
  if (!host || !engine.slideWidth) return 100;
  const s = Math.min(host.clientWidth / engine.slideWidth, host.clientHeight / engine.slideHeight);
  return Math.round(s * 100);
}
