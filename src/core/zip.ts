// Lazy ZIP reader. Parses the central directory once and inflates individual entries on demand,
// so opening a 200 MB PPTX to show slide 1 does not decompress every embedded video.
import { inflateSync, strFromU8 } from 'fflate';

export interface ZipEntry {
  name: string;
  method: number;
  compressedSize: number;
  size: number;
  localOffset: number;
}

const dv = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const utf8 = new TextDecoder('utf-8');

export class ZipArchive {
  readonly entries = new Map<string, ZipEntry>();
  private lower = new Map<string, string>();
  private cache = new Map<string, Uint8Array>();

  constructor(private data: Uint8Array) {
    const v = dv(data);
    // End of central directory: scan back up to 64 KiB + 22 for the signature.
    let eocd = -1;
    for (let i = data.length - 22; i >= Math.max(0, data.length - 65557); i--) {
      if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('Not a ZIP archive (no end-of-central-directory record)');
    let count = v.getUint16(eocd + 10, true);
    let cdOffset = v.getUint32(eocd + 16, true);
    // ZIP64
    if (cdOffset === 0xffffffff || count === 0xffff) {
      const loc = eocd - 20;
      if (loc >= 0 && v.getUint32(loc, true) === 0x07064b50) {
        const z64 = Number(v.getBigUint64(loc + 8, true));
        count = Number(v.getBigUint64(z64 + 32, true));
        cdOffset = Number(v.getBigUint64(z64 + 48, true));
      }
    }
    let p = cdOffset;
    for (let i = 0; i < count && p + 46 <= data.length; i++) {
      if (v.getUint32(p, true) !== 0x02014b50) break;
      const flags = v.getUint16(p + 8, true);
      const method = v.getUint16(p + 10, true);
      let compressedSize = v.getUint32(p + 20, true);
      let size = v.getUint32(p + 24, true);
      const nameLen = v.getUint16(p + 28, true), extraLen = v.getUint16(p + 30, true), commentLen = v.getUint16(p + 32, true);
      let localOffset = v.getUint32(p + 42, true);
      const nameBytes = data.subarray(p + 46, p + 46 + nameLen);
      const name = flags & 0x800 ? utf8.decode(nameBytes) : decodeCp437(nameBytes);
      // ZIP64 extended information extra field
      let e = p + 46 + nameLen;
      const eEnd = e + extraLen;
      while (e + 4 <= eEnd) {
        const id = v.getUint16(e, true), len = v.getUint16(e + 2, true);
        if (id === 0x0001) {
          let q = e + 4;
          if (size === 0xffffffff) { size = Number(v.getBigUint64(q, true)); q += 8; }
          if (compressedSize === 0xffffffff) { compressedSize = Number(v.getBigUint64(q, true)); q += 8; }
          if (localOffset === 0xffffffff) { localOffset = Number(v.getBigUint64(q, true)); }
        }
        e += 4 + len;
      }
      if (!name.endsWith('/')) {
        this.entries.set(name, { name, method, compressedSize, size, localOffset });
        this.lower.set(name.toLowerCase(), name);
      }
      p += 46 + nameLen + extraLen + commentLen;
    }
  }

  /** Case-insensitive lookup; OOXML part names are case-insensitive by spec. */
  resolve(name: string): string | undefined {
    const n = name.replace(/^\//, '');
    return this.entries.has(n) ? n : this.lower.get(n.toLowerCase());
  }
  has(name: string) { return this.resolve(name) !== undefined; }
  names() { return [...this.entries.keys()]; }

  bytes(name: string): Uint8Array | undefined {
    const key = this.resolve(name);
    if (!key) return undefined;
    const hit = this.cache.get(key);
    if (hit) return hit;
    const e = this.entries.get(key)!;
    const v = dv(this.data);
    const lo = e.localOffset;
    if (v.getUint32(lo, true) !== 0x04034b50) throw new Error(`Corrupt ZIP local header for ${key}`);
    const start = lo + 30 + v.getUint16(lo + 26, true) + v.getUint16(lo + 28, true);
    const raw = this.data.subarray(start, start + e.compressedSize);
    let out: Uint8Array;
    if (e.method === 0) out = raw;
    else if (e.method === 8) out = inflateSync(raw, { out: new Uint8Array(e.size) });
    else throw new Error(`Unsupported ZIP compression method ${e.method} for ${key}`);
    // Don't pin large binaries (media) in memory; XML parts are re-read often so cache them.
    if (out.byteLength < 4 * 1024 * 1024) this.cache.set(key, out);
    return out;
  }

  text(name: string): string | undefined {
    const b = this.bytes(name);
    if (!b) return undefined;
    // Strip UTF-8 BOM; XML parts may also be UTF-16 (rare) — honour BOM.
    if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
    if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
    return strFromU8(b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? b.subarray(3) : b);
  }

  /** Object URL for an embedded binary (image/media). Caller owns revocation via UrlPool. */
  blob(name: string, type?: string): Blob | undefined {
    const b = this.bytes(name);
    return b ? new Blob([b as BlobPart], { type: type || mimeFromName(name) }) : undefined;
  }
}

/** Peek at the names of the first local file headers without the central directory — used by
 *  format detection on the first 64 KiB of a file. */
export function peekLocalEntries(head: Uint8Array, max = 40): { name: string; method: number; data?: Uint8Array }[] {
  const v = dv(head);
  const out: { name: string; method: number; data?: Uint8Array }[] = [];
  let p = 0;
  while (p + 30 <= head.length && out.length < max && v.getUint32(p, true) === 0x04034b50) {
    const flags = v.getUint16(p + 6, true), method = v.getUint16(p + 8, true);
    const csize = v.getUint32(p + 18, true);
    const nl = v.getUint16(p + 26, true), xl = v.getUint16(p + 28, true);
    const name = utf8.decode(head.subarray(p + 30, p + 30 + nl));
    const dataStart = p + 30 + nl + xl;
    out.push({ name, method, data: method === 0 && dataStart + csize <= head.length ? head.subarray(dataStart, dataStart + csize) : undefined });
    if (flags & 0x08 || csize === 0xffffffff) break; // streamed entry: size unknown here
    p = dataStart + csize;
  }
  return out;
}

const CP437 = 'ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■ ';
function decodeCp437(b: Uint8Array) { let s = ''; for (const c of b) s += c < 128 ? String.fromCharCode(c) : CP437[c - 128]; return s; }

const MIME: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml',
  webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/emf', wmf: 'image/wmf', ico: 'image/x-icon',
  mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm', mov: 'video/quicktime', mp3: 'audio/mpeg', wav: 'audio/wav', m4a: 'audio/mp4',
  ttf: 'font/ttf', otf: 'font/otf', woff: 'font/woff', woff2: 'font/woff2', css: 'text/css', xhtml: 'application/xhtml+xml', html: 'text/html', htm: 'text/html',
};
export function mimeFromName(n: string): string { return MIME[n.toLowerCase().split('.').pop() || ''] || 'application/octet-stream'; }

/** Tracks object URLs so an adapter can release every one of them on destroy(). */
export class UrlPool {
  private urls: string[] = [];
  create(b: Blob): string { const u = URL.createObjectURL(b); this.urls.push(u); return u; }
  revokeAll() { for (const u of this.urls) URL.revokeObjectURL(u); this.urls = []; }
}

/** Resolve a relative OOXML/ODF/EPUB part reference against the referencing part. */
export function resolvePath(base: string, target: string): string {
  if (/^[a-z]+:/i.test(target)) return target;
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/');
  parts.pop();
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.' && seg !== '') parts.push(seg);
  }
  return parts.join('/');
}
