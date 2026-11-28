// Normalises every supported input (File, Blob, ArrayBuffer, typed array, URL) into a lazily
// read DocumentSource. Remote URLs are fetched once, with progress, and only when an adapter
// actually needs the bytes (PDF.js can stream a URL with range requests instead).
import { DocRenderError, type DocumentInput, type DocumentSource, type Progress } from './types';
import { decodeText } from './encoding';

const HEAD = 64 * 1024;

function toU8(v: ArrayBuffer | ArrayBufferView): Uint8Array {
  return v instanceof Uint8Array ? v : ArrayBuffer.isView(v) ? new Uint8Array(v.buffer, v.byteOffset, v.byteLength) : new Uint8Array(v);
}

function nameFromUrl(u: string): string | undefined {
  try {
    const p = new URL(u, globalThis.location?.href ?? 'http://local/').pathname;
    const n = decodeURIComponent(p.split('/').pop() || '');
    return n || undefined;
  } catch { return undefined; }
}

class MemorySource implements DocumentSource {
  constructor(private data: Uint8Array, readonly name?: string, readonly mimeType?: string, readonly url?: string) {}
  get size() { return this.data.byteLength; }
  async head() { return this.data.subarray(0, HEAD); }
  async bytes() { return this.data; }
  async blob() { return new Blob([this.data as BlobPart], { type: this.mimeType || 'application/octet-stream' }); }
  async text(enc?: string) { return decodeText(this.data, enc); }
}

class BlobSource implements DocumentSource {
  private cache?: Promise<Uint8Array>;
  readonly url = undefined;
  constructor(private b: Blob, readonly name?: string, readonly mimeType = b.type || undefined) {}
  get size() { return this.b.size; }
  async head() { return new Uint8Array(await this.b.slice(0, HEAD).arrayBuffer()); }
  bytes() { return (this.cache ??= this.b.arrayBuffer().then((a) => new Uint8Array(a))); }
  async blob() { return this.b; }
  async text(enc?: string) { return decodeText(await this.bytes(), enc); }
}

class UrlSource implements DocumentSource {
  private cache?: Promise<Uint8Array>;
  private _size?: number;
  private _mime?: string;
  readonly name: string | undefined;
  readonly url: string;
  constructor(url: string, private init: RequestInit | undefined, name: string | undefined, private onProgress?: (p: Progress) => void, private signal?: AbortSignal) {
    // Keep an absolute URL so adapters can resolve relative references (Markdown images, PDF ranges).
    try { this.url = new URL(url, globalThis.location?.href).href; } catch { this.url = url; }
    this.name = name ?? nameFromUrl(this.url);
  }
  get size() { return this._size; }
  get mimeType() { return this._mime; }
  async head() {
    // A ranged request avoids downloading a large file just to sniff it; servers that ignore
    // Range simply return the whole body, which we then cache.
    if (this.cache) return (await this.cache).subarray(0, HEAD);
    try {
      // cache: 'no-store' keeps the partial response out of the HTTP cache. Otherwise Chromium may
      // stitch the cached 206 into the later full download and hand back a 200 with a corrupt body
      // (reproduced against Tornado/Streamlit static serving).
      const r = await fetch(this.url, { cache: 'no-store', ...this.init, signal: this.signal, headers: { ...(this.init?.headers as Record<string, string>), Range: `bytes=0-${HEAD - 1}` } });
      if (r.status === 206) {
        this._mime ??= r.headers.get('content-type')?.split(';')[0] || undefined;
        const total = r.headers.get('content-range')?.split('/')[1];
        if (total && total !== '*') this._size = parseInt(total, 10);
        return new Uint8Array(await r.arrayBuffer());
      }
      if (r.ok) { this.cache = this.consume(r); return (await this.cache).subarray(0, HEAD); }
      throw new DocRenderError(`HTTP ${r.status} fetching ${this.url}`, 'FETCH_FAILED');
    } catch (e) {
      if (e instanceof DocRenderError) throw e;
      if ((e as Error).name === 'AbortError') throw new DocRenderError('Aborted', 'ABORTED');
      return (await this.bytes()).subarray(0, HEAD);
    }
  }
  bytes() {
    return (this.cache ??= this.download());
  }
  /** Full download with an integrity check: a body shorter or longer than the size the server
   *  announced (Content-Range total from head(), or Content-Length) is refetched once bypassing the
   *  HTTP cache, then rejected rather than handed to a parser as silently corrupt bytes. */
  private async download(): Promise<Uint8Array> {
    const expected = this._size;
    for (let attempt = 0; ; attempt++) {
      let r: Response;
      try {
        r = await fetch(this.url, { ...(attempt ? { cache: 'reload' as RequestCache } : {}), ...this.init, signal: this.signal });
      } catch (e) {
        throw (e as Error).name === 'AbortError' ? new DocRenderError('Aborted', 'ABORTED') : new DocRenderError(`Network error fetching ${this.url}: ${(e as Error).message}`, 'FETCH_FAILED', [e]);
      }
      if (!r.ok) throw new DocRenderError(`HTTP ${r.status} fetching ${this.url}`, 'FETCH_FAILED');
      const encoded = !!r.headers.get('content-encoding') && r.headers.get('content-encoding') !== 'identity';
      const announced = encoded ? undefined : parseInt(r.headers.get('content-length') || '', 10);
      const body = await this.consume(r);
      const want = expected ?? (Number.isFinite(announced) ? announced : undefined);
      if (want === undefined || body.byteLength === want) return body;
      if (attempt >= 1) throw new DocRenderError(`Incomplete download of ${this.url}: received ${body.byteLength} of ${want} bytes`, 'FETCH_FAILED');
    }
  }
  private async consume(r: Response): Promise<Uint8Array> {
    this._mime ??= r.headers.get('content-type')?.split(';')[0] || undefined;
    const len = parseInt(r.headers.get('content-length') || '', 10);
    if (Number.isFinite(len)) this._size = len;
    if (!r.body) { const b = new Uint8Array(await r.arrayBuffer()); this._size = b.byteLength; return b; }
    const reader = r.body.getReader();
    const chunks: Uint8Array[] = [];
    let loaded = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value); loaded += value.byteLength;
      this.onProgress?.({ phase: 'fetch', loaded, total: this._size });
    }
    const out = new Uint8Array(loaded);
    let o = 0;
    for (const c of chunks) { out.set(c, o); o += c.byteLength; }
    this._size = loaded;
    return out;
  }
  async blob() { return new Blob([(await this.bytes()) as BlobPart], { type: this._mime || 'application/octet-stream' }); }
  async text(enc?: string) { return decodeText(await this.bytes(), enc); }
}

export interface SourceOptions { onProgress?: (p: Progress) => void; signal?: AbortSignal }

export function createSource(input: DocumentInput, opts: SourceOptions = {}): DocumentSource {
  if (input == null) throw new DocRenderError('No document input given', 'INVALID_INPUT');
  if (typeof input === 'string') return new UrlSource(input, undefined, undefined, opts.onProgress, opts.signal);
  if (input instanceof URL) return new UrlSource(input.href, undefined, undefined, opts.onProgress, opts.signal);
  if (typeof File !== 'undefined' && input instanceof File) return new BlobSource(input, input.name);
  if (input instanceof Blob) return new BlobSource(input);
  if (input instanceof ArrayBuffer || ArrayBuffer.isView(input)) return new MemorySource(toU8(input));
  if ('url' in input) return new UrlSource(String(input.url), input.init, input.name, opts.onProgress, opts.signal);
  if ('data' in input) {
    const d = input.data;
    return d instanceof Blob ? new BlobSource(d, input.name, input.mimeType ?? (d.type || undefined)) : new MemorySource(toU8(d), input.name, input.mimeType);
  }
  throw new DocRenderError('Unsupported input type', 'INVALID_INPUT');
}

export function extensionOf(name: string | undefined): string | undefined {
  const m = name?.toLowerCase().match(/\.([a-z0-9]+)$/);
  return m?.[1];
}
