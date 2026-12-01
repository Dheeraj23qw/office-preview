/**
 * Minimal random-access ZIP reader with streaming inflate.
 *
 * Reads the central directory directly so any single part can be inflated on demand,
 * in chunks, without decompressing the rest of the package. Large sheet XML is streamed
 * to the parser in ~1 MB text chunks, which keeps peak memory far below
 * "inflate everything, then parse a 150 MB string".
 */
import { Inflate, inflateSync, unzipSync } from 'fflate';

export interface ZipLimits {
  maxEntries: number;
  maxEntryBytes: number;
  maxTotalBytes: number;
}

interface Entry {
  name: string;
  method: number;
  flags: number;
  compressedSize: number;
  size: number;
  localHeaderOffset: number;
}

const EOCD_SIG = 0x06054b50;
const CD_SIG = 0x02014b50;
const LOCAL_SIG = 0x04034b50;

export class ZipError extends Error {}

export class ZipReader {
  private readonly bytes: Uint8Array;
  private readonly view: DataView;
  private readonly entries = new Map<string, Entry>();
  /** OPC part names are case-insensitive; relationship targets don't always match the ZIP name's case. */
  private readonly lower = new Map<string, string>();
  /** Set when the archive uses ZIP64 records; we fall back to fflate's whole-archive reader. */
  private fallback?: Record<string, Uint8Array>;
  private readonly limits: ZipLimits;

  constructor(bytes: Uint8Array, limits: ZipLimits) {
    this.bytes = bytes;
    this.limits = limits;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.readCentralDirectory();
  }

  has(name: string): boolean {
    return this.entry(name) !== undefined || !!this.fallback?.[name];
  }

  private entry(name: string): Entry | undefined {
    return this.entries.get(name) ?? this.entries.get(this.lower.get(name.toLowerCase()) ?? '');
  }

  names(): string[] {
    return this.fallback ? Object.keys(this.fallback) : [...this.entries.keys()];
  }

  size(name: string): number {
    return this.entry(name)?.size ?? this.fallback?.[name]?.length ?? 0;
  }

  /** Inflate a whole part (use for small parts: styles, workbook, rels, media). */
  read(name: string): Uint8Array | undefined {
    if (this.fallback) return this.fallback[name];
    const e = this.entry(name);
    if (!e) return undefined;
    if (e.size > this.limits.maxEntryBytes) throw new ZipError(`Entry ${e.name} exceeds size limit`);
    const data = this.compressedData(e);
    if (e.method === 0) return data.slice();
    const out = inflateSync(data, { out: new Uint8Array(e.size) });
    return out;
  }

  readText(name: string): string | undefined {
    const b = this.read(name);
    return b ? new TextDecoder('utf-8').decode(b) : undefined;
  }

  /**
   * Stream a part as UTF-8 text chunks. `onText` receives decoded text; returning `false`
   * stops early (used when a cell limit is reached).
   */
  streamText(name: string, onText: (text: string, bytesDone: number) => boolean | void, inputChunk = 256 * 1024): void {
    const decoder = new TextDecoder('utf-8');
    if (this.fallback) {
      const b = this.fallback[name];
      if (b) onText(decoder.decode(b), b.length);
      return;
    }
    const e = this.entry(name);
    if (!e) throw new ZipError(`Missing part ${name}`);
    const data = this.compressedData(e);
    let produced = 0;
    let stopped = false;
    if (e.method === 0) {
      for (let i = 0; i < data.length && !stopped; i += inputChunk * 4) {
        const chunk = data.subarray(i, Math.min(data.length, i + inputChunk * 4));
        produced += chunk.length;
        if (onText(decoder.decode(chunk, { stream: true }), produced) === false) stopped = true;
      }
      if (!stopped) onText(decoder.decode(), produced);
      return;
    }
    const inflater = new Inflate((chunk, final) => {
      if (stopped) return;
      produced += chunk.length;
      // Declared sizes can lie; enforce the limit on what actually comes out.
      if (produced > this.limits.maxEntryBytes || produced > e.size * 1.05 + 1024) {
        stopped = true;
        throw new ZipError(`Part ${name} inflates beyond its declared/allowed size`);
      }
      const text = decoder.decode(chunk, { stream: !final });
      if (onText(text, produced) === false) stopped = true;
    });
    for (let i = 0; i < data.length && !stopped; i += inputChunk) {
      inflater.push(data.subarray(i, Math.min(data.length, i + inputChunk)), i + inputChunk >= data.length);
    }
  }

  private compressedData(e: Entry): Uint8Array {
    const o = e.localHeaderOffset;
    if (o < 0 || o + 30 > this.bytes.length || this.view.getUint32(o, true) !== LOCAL_SIG) throw new ZipError(`Bad local header for ${e.name}`);
    const nameLen = this.view.getUint16(o + 26, true);
    const extraLen = this.view.getUint16(o + 28, true);
    const start = o + 30 + nameLen + extraLen;
    if (start + e.compressedSize > this.bytes.length) throw new ZipError(`Truncated data for ${e.name}`);
    return this.bytes.subarray(start, start + e.compressedSize);
  }

  private readCentralDirectory(): void {
    const b = this.bytes;
    let eocd = -1;
    for (let i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
      if (this.view.getUint32(i, true) === EOCD_SIG) { eocd = i; break; }
    }
    if (eocd < 0) throw new ZipError('End of central directory not found (truncated or not a ZIP)');
    const count = this.view.getUint16(eocd + 10, true);
    const cdOffset = this.view.getUint32(eocd + 16, true);
    if (count === 0xffff || cdOffset === 0xffffffff) {
      let entries = 0;
      let total = 0;
      try {
        this.fallback = unzipSync(b, {
          filter: (f) => {
            entries++;
            if (entries > this.limits.maxEntries) throw new ZipError('Too many ZIP entries');
            if (f.originalSize > this.limits.maxEntryBytes) throw new ZipError(`Entry ${f.name} exceeds size limit`);
            total += f.originalSize;
            if (total > this.limits.maxTotalBytes) throw new ZipError('Archive exceeds total size limit');
            return true;
          },
        });
      } catch (err) {
        if (err instanceof ZipError) throw err;
        throw new ZipError('Corrupted ZIP64 archive');
      }
      return;
    }
    if (count > this.limits.maxEntries) throw new ZipError('Too many ZIP entries');
    let p = cdOffset;
    let total = 0;
    const utf8 = new TextDecoder('utf-8');
    for (let i = 0; i < count; i++) {
      if (p + 46 > b.length || this.view.getUint32(p, true) !== CD_SIG) throw new ZipError('Corrupted central directory');
      const flags = this.view.getUint16(p + 8, true);
      const method = this.view.getUint16(p + 10, true);
      const compressedSize = this.view.getUint32(p + 20, true);
      const size = this.view.getUint32(p + 24, true);
      const nameLen = this.view.getUint16(p + 28, true);
      const extraLen = this.view.getUint16(p + 30, true);
      const commentLen = this.view.getUint16(p + 32, true);
      const localHeaderOffset = this.view.getUint32(p + 42, true);
      const name = utf8.decode(b.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      if (flags & 1) throw new ZipError(`Encrypted ZIP entry ${name}`);
      if (method !== 0 && method !== 8) continue; // unsupported compression: treat as absent
      if (size > this.limits.maxEntryBytes) throw new ZipError(`Entry ${name} exceeds size limit`);
      total += size;
      if (total > this.limits.maxTotalBytes) throw new ZipError('Archive exceeds total size limit');
      this.entries.set(name, { name, method, flags, compressedSize, size, localHeaderOffset });
      this.lower.set(name.toLowerCase(), name);
    }
  }
}

/** Resolve an OPC relationship target against the folder of its source part. */
export function resolvePartPath(sourcePart: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const base = sourcePart.includes('/') ? sourcePart.slice(0, sourcePart.lastIndexOf('/')).split('/') : [];
  for (const seg of target.split('/')) {
    if (seg === '..') base.pop();
    else if (seg !== '.' && seg !== '') base.push(seg);
  }
  return base.join('/');
}

/** `xl/worksheets/sheet1.xml` -> `xl/worksheets/_rels/sheet1.xml.rels` */
export function relsPathFor(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}
