import { useCallback, useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import type { ViewerProps } from '../../core/types.ts';
import { collectBlobUrls, sanitizeRenderedDom } from '../../core/sanitize.ts';
import { useZoom } from '../../hooks/useZoom.ts';
import { Toolbar, ToolbarGroup, ToolButton, ZoomControls } from '../../components/Toolbar.tsx';
import { IconFit, IconLeft, IconRight } from '../../components/Icons.tsx';

/**
 * DOCX via docx-preview (Apache-2.0). The library is imported lazily so its code only loads
 * when a Word file is opened. Rendering happens into a private child element per render
 * pass, so a superseded/cancelled pass (StrictMode, fast file switching) can be discarded
 * without interfering with the live one.
 */
export default function DocxViewer({ doc, onReady, onError }: ViewerProps) {
  const host = useRef<HTMLDivElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const zoom = useZoom(1);
  const [pages, setPages] = useState<HTMLElement[]>([]);
  const [current, setCurrent] = useState(0);

  useEffect(() => {
    const hostEl = host.current;
    if (!hostEl) return;
    const t0 = performance.now();
    let cancelled = false;
    // Render off-DOM so untrusted elements and <style> blocks never enter the live DOM
    // before sanitizeRenderedDom() strips unsafe links, attributes, and CSS URLs.
    const body = document.createElement('div');
    const styles = document.createElement('div');

    (async () => {
      try {
        await renderAsync(doc.data, body, styles, {
          className: 'docx',
          inWrapper: true,
          breakPages: true,
          ignoreLastRenderedPageBreak: false, // use Word's saved page breaks for realistic pagination
          experimental: true, // tab stops etc.
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
          renderEndnotes: true,
          renderComments: false,
          renderChanges: false,
          // SECURITY: altChunks embed raw HTML that docx-preview injects via an unsandboxed
          // same-origin <iframe srcdoc>. Never render them for untrusted input.
          renderAltChunks: false,
          useBase64URL: false, // blob: URLs, tracked and revoked on unmount
          trimXmlDeclaration: true,
        });
        if (cancelled) {
          collectBlobUrls(body, styles).forEach((u) => URL.revokeObjectURL(u));
          return;
        }
        const removed = sanitizeRenderedDom(styles) + sanitizeRenderedDom(body);
        hostEl.append(styles, body);
        const sections = Array.from(body.querySelectorAll<HTMLElement>('section.docx'));
        setPages(sections);
        requestAnimationFrame(() =>
          requestAnimationFrame(() => {
            if (cancelled) return;
            onReady({
              renderMs: performance.now() - t0,
              summary: `${sections.length} page${sections.length === 1 ? '' : 's'}`,
              notes: [
                'Pagination follows explicit and Word-saved page breaks (docx-preview does not re-flow pages).',
                ...(removed ? [`${removed} unsafe element(s)/attribute(s) neutralised`] : []),
              ],
            });
          }),
        );
      } catch (err) {
        if (!cancelled) onError(err);
      }
    })();

    return () => {
      cancelled = true;
      // Free images/fonts docx-preview created as blob: URLs (it never revokes them itself).
      collectBlobUrls(body, styles).forEach((u) => URL.revokeObjectURL(u));
      body.remove();
      styles.remove();
    };
  }, [doc, onReady, onError]);

  // Track which page is in view for the page indicator.
  useEffect(() => {
    if (!pages.length || !scroller.current) return;
    const io = new IntersectionObserver(
      (entries) => {
        const best = entries.filter((e) => e.isIntersecting).sort((a, b) => b.intersectionRatio - a.intersectionRatio)[0];
        if (best) setCurrent(pages.indexOf(best.target as HTMLElement));
      },
      { root: scroller.current, threshold: [0.1, 0.5, 0.9] },
    );
    pages.forEach((p) => io.observe(p));
    return () => io.disconnect();
  }, [pages]);

  const goTo = useCallback((i: number) => pages[Math.max(0, Math.min(pages.length - 1, i))]?.scrollIntoView({ block: 'start' }), [pages]);
  const fitWidth = () => {
    const page = pages[0];
    const sc = scroller.current;
    if (!page || !sc) return;
    zoom.setZoom((sc.clientWidth - 48) / page.offsetWidth);
  };

  return (
    <div className="viewer docx-viewer" data-testid="docx-viewer">
      <Toolbar label="Document tools">
        <ToolbarGroup>
          <ToolButton label="Previous page" onClick={() => goTo(current - 1)} disabled={current <= 0} testId="prev-page">
            <IconLeft />
          </ToolButton>
          <span className="counter" data-testid="page-counter">
            Page {pages.length ? current + 1 : 0} / {pages.length}
          </span>
          <ToolButton label="Next page" onClick={() => goTo(current + 1)} disabled={current >= pages.length - 1} testId="next-page">
            <IconRight />
          </ToolButton>
        </ToolbarGroup>
        <ZoomControls
          api={zoom}
          extra={
            <ToolButton label="Fit to width" onClick={fitWidth} testId="fit-width">
              <IconFit />
            </ToolButton>
          }
        />
      </Toolbar>
      <div className="docx-scroll" ref={scroller} tabIndex={0} aria-label="Document pages">
        {/* CSS zoom scales layout (not just paint), so scroll extents stay correct. */}
        <div className="docx-host" ref={host} style={{ zoom: zoom.zoom }} />
      </div>
    </div>
  );
}
