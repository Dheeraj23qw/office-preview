import type { ZipReader } from './zip.ts';
import type { Tag } from './xml.ts';

/**
 * Stream a part's XML through `onTag`, chunk by chunk, with a hand-written scanner
 * (about 3x faster than a regex on multi-million-cell sheets).
 *
 * Within each chunk only the region before the last '<' is processed: every tag there is
 * complete and its trailing text ends before that '<'. The rest is carried into the next
 * chunk. `onTag` may call `textAfter(buf, tag.end)` safely. Return `false` to stop.
 */
export function streamTags(
  zip: ZipReader,
  part: string,
  onTag: (tag: Tag, buf: string) => boolean | void,
  onProgress?: (bytesDone: number, total: number) => void,
): void {
  const total = zip.size(part);
  let carry = '';
  let stop = false;
  const tag: Tag = { closing: false, name: '', attrs: '', selfClosing: false, end: 0 };

  const process = (buf: string, limit: number) => {
    let i = buf.indexOf('<');
    while (i >= 0 && i < limit) {
      let j = i + 1;
      let c = buf.charCodeAt(j);
      if (c === 63 /* ? */ || c === 33 /* ! */) {
        // PI, comment, CDATA or DOCTYPE: skip to the matching terminator.
        const term = buf.startsWith('<!--', i) ? '-->' : buf.startsWith('<![CDATA[', i) ? ']]>' : '>';
        const e = buf.indexOf(term, j);
        if (e < 0) return;
        i = buf.indexOf('<', e + term.length);
        continue;
      }
      const closing = c === 47; /* / */
      if (closing) j++;
      // name (strip prefix)
      const nameStart = j;
      let colon = -1;
      for (; j < buf.length; j++) {
        c = buf.charCodeAt(j);
        if (c === 32 || c === 9 || c === 10 || c === 13 || c === 47 || c === 62) break;
        if (c === 58) colon = j;
      }
      const name = buf.slice(colon >= 0 ? colon + 1 : nameStart, j);
      // attributes: find '>' outside quotes
      const attrStart = j;
      let quote = 0;
      for (; j < buf.length; j++) {
        c = buf.charCodeAt(j);
        if (quote) { if (c === quote) quote = 0; }
        else if (c === 34 || c === 39) quote = c;
        else if (c === 62) break;
      }
      if (j >= buf.length) return;
      const selfClosing = buf.charCodeAt(j - 1) === 47;
      tag.closing = closing;
      tag.name = name;
      tag.attrs = buf.slice(attrStart, selfClosing ? j - 1 : j);
      tag.selfClosing = selfClosing;
      tag.end = j + 1;
      if (name && onTag(tag, buf) === false) { stop = true; return; }
      i = buf.indexOf('<', j + 1);
    }
  };

  zip.streamText(part, (text, done) => {
    const buf = carry + text;
    const lastLt = buf.lastIndexOf('<');
    if (lastLt <= 0) { carry = buf; return; }
    process(buf, lastLt);
    carry = buf.slice(lastLt);
    onProgress?.(done, total);
    return !stop;
  });
  if (!stop && carry) process(carry, carry.length);
}

/**
 * Fast unprefixed attribute lookup for hot tags (<c r s t>, <row r ht>).
 * Equivalent to xml.attr() for plain attribute names, without regex.
 */
export function fastAttr(attrs: string, name: string): string | undefined {
  let from = 0;
  for (;;) {
    const k = attrs.indexOf(name, from);
    if (k < 0) return undefined;
    const before = attrs.charCodeAt(k - 1);
    let e = k + name.length;
    while (attrs.charCodeAt(e) === 32) e++;
    if ((k === 0 || before === 32 || before === 9 || before === 10 || before === 13) && attrs.charCodeAt(e) === 61 /* = */) {
      e++;
      while (attrs.charCodeAt(e) === 32) e++;
      const q = attrs.charCodeAt(e);
      if (q !== 34 && q !== 39) return undefined;
      const end = attrs.indexOf(q === 34 ? '"' : "'", e + 1);
      return end < 0 ? undefined : attrs.slice(e + 1, end);
    }
    from = k + 1;
  }
}
