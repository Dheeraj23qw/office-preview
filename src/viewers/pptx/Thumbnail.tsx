import { memo, useEffect, useRef } from 'react';
import type { PptxViewer as Engine } from '@aiden0z/pptx-renderer';
import { sanitizeRenderedDom } from '../../core/sanitize.ts';

const THUMB_W = 168;

/**
 * A slide preview that only mounts while near the viewport and is disposed when it scrolls
 * far away, so a 150-slide deck never keeps 150 live slide DOMs.
 */
export const Thumbnail = memo(function Thumbnail(props: { engine: Engine; index: number; active: boolean; aspect: number; onSelect: (i: number) => void }) {
  const { engine, index, active, aspect, onSelect } = props;
  const box = useRef<HTMLDivElement>(null);
  const btn = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    const el = box.current;
    if (!el) return;
    let handle: ReturnType<Engine['renderThumbnailToContainer']> = null;
    const io = new IntersectionObserver(
      ([entry]) => {
        if (entry.isIntersecting && !handle) {
          try {
            handle = engine.renderThumbnailToContainer(index, el, { width: THUMB_W });
            void handle?.ready?.then(() => sanitizeRenderedDom(el));
          } catch {
            el.textContent = 'Preview unavailable';
          }
        } else if (!entry.isIntersecting && handle) {
          handle.dispose();
          handle = null;
          el.replaceChildren();
        }
      },
      { rootMargin: '600px 0px' },
    );
    io.observe(el);
    return () => {
      io.disconnect();
      handle?.dispose();
      el.replaceChildren();
    };
  }, [engine, index]);

  useEffect(() => {
    if (active) btn.current?.scrollIntoView({ block: 'nearest' });
  }, [active]);

  return (
    <button ref={btn} type="button" className={`thumb${active ? ' active' : ''}`} onClick={() => onSelect(index)} aria-label={`Go to slide ${index + 1}`} aria-current={active}>
      <span className="thumb-num">{index + 1}</span>
      <div className="thumb-box" ref={box} style={{ width: THUMB_W, height: Math.round(THUMB_W * aspect) }} />
    </button>
  );
});
