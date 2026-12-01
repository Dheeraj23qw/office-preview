/**
 * Post-render hardening for DOM produced by third-party renderers.
 *
 * Renderers here build DOM with createElement/textContent, so document text cannot become
 * markup. What *can* come from the document is attribute values (link targets, image
 * sources) and occasionally active elements. This pass removes anything executable and
 * neutralises unsafe URLs. It is defence-in-depth on top of the production CSP.
 */

const SAFE_LINK = /^(https?:|mailto:|tel:|#)/i;
const SAFE_MEDIA = /^(blob:|data:image\/(png|jpe?g|gif|webp|bmp|svg\+xml);|data:font\/|data:application\/(font|x-font|octet-stream))/i;
const ACTIVE_TAGS = 'script, iframe, frame, object, embed, applet, form, base, meta, link';
const SVG_ANIM_TAGS = 'animate, animatemotion, animatetransform, set';
const URL_ATTRS = ['src', 'srcset', 'href', 'xlink:href', 'action', 'formaction', 'poster', 'background'];
const CSS_URL_RE = /url\(\s*(?:"([^"]*)"|'([^']*)'|([^)\s]+))\s*\)/gi;
const CSS_IMPORT_RE = /@import\b[^;]*(;|$)/gi;

function isSafeSrcset(value: string): boolean {
  const candidates = value.split(',').map((s) => s.trim()).filter(Boolean);
  return candidates.length > 0 && candidates.every((c) => {
    const url = c.split(/\s+/)[0] ?? '';
    return url.startsWith('#') || SAFE_MEDIA.test(url);
  });
}

function sanitizeCssText(css: string): { css: string; changed: number } {
  let changed = 0;
  let out = css.replace(CSS_IMPORT_RE, () => { changed++; return ''; });
  out = out.replace(CSS_URL_RE, (full, q1: string | undefined, q2: string | undefined, q3: string | undefined) => {
    const url = (q1 ?? q2 ?? q3 ?? '').trim();
    if (!url || url.startsWith('#') || SAFE_MEDIA.test(url)) return full;
    changed++;
    return 'url()';
  });
  if (/expression\s*\(/i.test(out)) {
    out = out.replace(/expression\s*\([^)]*\)/gi, () => { changed++; return 'none'; });
  }
  return { css: out, changed };
}

export function sanitizeRenderedDom(root: ParentNode): number {
  let removed = 0;
  root.querySelectorAll(ACTIVE_TAGS).forEach((el) => {
    el.remove();
    removed++;
  });

  // Neutralise SVG animation elements that target URL or event-handler attributes.
  root.querySelectorAll(SVG_ANIM_TAGS).forEach((el) => {
    const target = (el.getAttribute('attributeName') ?? '').trim().toLowerCase();
    if (URL_ATTRS.includes(target) || target.startsWith('on')) {
      el.remove();
      removed++;
    }
  });

  // Neutralise external @import / url() loads inside <style> blocks.
  root.querySelectorAll('style').forEach((el) => {
    const raw = el.textContent ?? '';
    if (/@import|url\(|expression\s*\(/i.test(raw)) {
      const { css, changed } = sanitizeCssText(raw);
      if (changed > 0) {
        el.textContent = css;
        removed += changed;
      }
    }
  });

  const walker = document.createTreeWalker(root as Node, NodeFilter.SHOW_ELEMENT);
  for (let node = walker.currentNode as Element | null; node; node = walker.nextNode() as Element | null) {
    if (!(node instanceof Element)) continue;
    for (const attr of Array.from(node.attributes)) {
      const name = attr.name.toLowerCase();
      if (name.startsWith('on')) {
        node.removeAttribute(attr.name);
        removed++;
        continue;
      }
      if (name === 'style' && /url\(|expression\s*\(/i.test(attr.value)) {
        const { css, changed } = sanitizeCssText(attr.value);
        if (changed > 0) {
          node.setAttribute('style', css);
          removed += changed;
        }
        continue;
      }
      if (!URL_ATTRS.includes(name)) continue;
      const value = attr.value.trim();
      const isLink = node.tagName === 'A' || node.tagName.toLowerCase() === 'a';
      // Same-document fragments (#id) are needed by SVG <use>/gradients and internal bookmarks.
      const ok =
        value === '' ||
        (name === 'srcset'
          ? isSafeSrcset(value)
          : value.startsWith('#') || (isLink && (name === 'href' || name === 'xlink:href') ? SAFE_LINK.test(value) : SAFE_MEDIA.test(value)));
      if (!ok) {
        node.removeAttribute(attr.name);
        if (isLink) node.setAttribute('title', 'Link removed by viewer (unsafe protocol)');
        removed++;
      }
    }
    if ((node.tagName === 'A' || node.tagName.toLowerCase() === 'a') && node.getAttribute('href') && !node.getAttribute('href')!.startsWith('#')) {
      node.setAttribute('target', '_blank');
      node.setAttribute('rel', 'noopener noreferrer nofollow');
    }
  }
  return removed;
}

/** Collect blob: URLs referenced from rendered DOM and inline styles so they can be revoked. */
export function collectBlobUrls(...roots: (ParentNode | null | undefined)[]): Set<string> {
  const urls = new Set<string>();
  const re = /blob:[^\s"')]+/g;
  for (const root of roots) {
    if (!root) continue;
    root.querySelectorAll('[src^="blob:"], [href^="blob:"]').forEach((el) => {
      const v = el.getAttribute('src') ?? el.getAttribute('href');
      if (v) urls.add(v);
    });
    root.querySelectorAll('style, [style*="blob:"]').forEach((el) => {
      const text = el.tagName === 'STYLE' ? el.textContent ?? '' : el.getAttribute('style') ?? '';
      for (const m of text.matchAll(re)) urls.add(m[0]);
    });
  }
  return urls;
}
