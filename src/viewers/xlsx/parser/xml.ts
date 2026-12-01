/**
 * Tiny, allocation-light XML tag scanner for SpreadsheetML.
 *
 * Not a general XML parser: it recognises start/end/self-closing tags with quoted
 * attributes, strips namespace prefixes (so transitional `c`, strict `x:c` and
 * `xdr:pic` all match by local name) and lets callers pull the text that follows a tag.
 * Comments, PIs and DOCTYPEs are skipped naturally because their names don't start with a
 * letter. No entity expansion beyond the five predefined + numeric refs (no XXE possible).
 */

// <(/)?(prefix:)?(local)(attrs)\s*(/)?>
export const TAG_RE = /<(\/?)(?:[A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)((?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;

export interface Tag {
  closing: boolean;
  name: string;
  attrs: string;
  selfClosing: boolean;
  /** Index just after the tag's '>' */
  end: number;
}

export function* tags(xml: string, from = 0, to = xml.length): Generator<Tag> {
  const re = new RegExp(TAG_RE.source, 'g');
  re.lastIndex = from;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) && m.index < to) {
    yield { closing: m[1] === '/', name: m[2], attrs: m[3], selfClosing: m[4] === '/', end: re.lastIndex };
  }
}

const attrCache = new Map<string, RegExp>();
/** Read one attribute (namespace prefix ignored, e.g. `r:id` matches `id` when asked for `r:id` or `id`). */
export function attr(attrs: string, name: string): string | undefined {
  if (!attrs) return undefined;
  let re = attrCache.get(name);
  if (!re) {
    const local = name.includes(':') ? name.split(':')[1] : name;
    re = new RegExp(`(?:^|\\s)(?:[\\w.-]+:)?${local.replace(/[.-]/g, '\\$&')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
    attrCache.set(name, re);
  }
  const m = re.exec(attrs);
  if (!m) return undefined;
  const v = m[1] ?? m[2];
  return v.includes('&') ? decodeEntities(v) : v;
}

export function numAttr(attrs: string, name: string): number | undefined {
  const v = attr(attrs, name);
  if (v === undefined || v === '') return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

export function boolAttr(attrs: string, name: string, dflt = false): boolean {
  const v = attr(attrs, name);
  if (v === undefined) return dflt;
  return v === '1' || v === 'true' || v === 'on';
}

/** Text immediately following a start tag, up to the next '<'. */
export function textAfter(xml: string, end: number): string {
  const lt = xml.indexOf('<', end);
  const raw = xml.slice(end, lt < 0 ? xml.length : lt);
  return raw.includes('&') ? decodeEntities(raw) : raw;
}

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
export function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) => {
    if (e[0] !== '#') return NAMED[e];
    const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
  });
}

/** OOXML escapes control characters in strings as _xHHHH_. */
export function decodeOoxmlEscapes(s: string): string {
  return s.includes('_x') ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))) : s;
}

/** Parse an OPC .rels part into Id -> {target, type, external}. */
export function parseRels(xml: string | undefined): Map<string, { target: string; type: string; external: boolean }> {
  const out = new Map<string, { target: string; type: string; external: boolean }>();
  if (!xml) return out;
  for (const t of tags(xml)) {
    if (t.closing || t.name !== 'Relationship') continue;
    const id = attr(t.attrs, 'Id');
    const target = attr(t.attrs, 'Target');
    if (id && target !== undefined) {
      out.set(id, { target, type: attr(t.attrs, 'Type') ?? '', external: attr(t.attrs, 'TargetMode') === 'External' });
    }
  }
  return out;
}
