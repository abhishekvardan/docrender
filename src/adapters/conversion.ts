// Server-side conversion fallback. For formats a browser cannot lay out natively (legacy binary
// Office, or anything a deployment prefers to normalise), the file is POSTed to
// `options.conversionEndpoint`, which must return a PDF (e.g. a thin wrapper around LibreOffice
// `soffice --convert-to pdf`, Gotenberg, or ONLYOFFICE Document Server's ConvertService). The
// PDF is then rendered with PDF.js. Only used when an endpoint is configured.
import type { AdapterDocument, RenderAdapter, RenderContext } from '../core/types';
import { createSource } from '../core/source';

export const conversionAdapter: RenderAdapter = {
  id: 'conversion',
  name: 'Server conversion → PDF',
  formats: ['doc', 'ppt', 'xls', 'pps', 'wpd', 'pub', 'vsd', 'odg', 'key', 'pages', 'numbers'],
  fidelity: 'high',
  priority: -100,
  canRender(ctx) { return ctx.options.conversionEndpoint ? true : 'no conversionEndpoint configured'; },
  async render(ctx: RenderContext): Promise<AdapterDocument> {
    const endpoint = ctx.options.conversionEndpoint!;
    const o = ctx.adapterOptions as { headers?: Record<string, string>; field?: string; credentials?: RequestCredentials };
    const form = new FormData();
    form.append(o.field ?? 'file', await ctx.source.blob(), ctx.source.name ?? `document.${ctx.detected.format}`);
    form.append('format', String(ctx.detected.format));
    ctx.progress({ phase: 'fetch', message: 'Converting on server' });
    const r = await fetch(endpoint, { method: 'POST', body: form, headers: o.headers, credentials: o.credentials ?? 'same-origin', signal: ctx.signal });
    if (!r.ok) throw new Error(`Conversion service returned HTTP ${r.status}`);
    const pdf = new Uint8Array(await r.arrayBuffer());
    if (!(pdf[0] === 0x25 && pdf[1] === 0x50 && pdf[2] === 0x44 && pdf[3] === 0x46)) throw new Error('Conversion service did not return a PDF');
    const { pdfAdapter } = await import('./pdf');
    const doc = await pdfAdapter.render({ ...ctx, source: createSource({ data: pdf, name: `${ctx.source.name ?? 'document'}.pdf`, mimeType: 'application/pdf' }), detected: { ...ctx.detected, format: 'pdf' }, adapterOptions: ctx.options.adapterOptions?.pdfjs ?? {} });
    doc.metadata = { ...doc.metadata, convertedFrom: ctx.detected.format };
    return doc;
  },
};

/** Last resort for unknown/binary files: text if it decodes cleanly, otherwise a hex dump. */
export const rawAdapter: RenderAdapter = {
  id: 'raw',
  name: 'Raw content',
  formats: ['*'],
  fidelity: 'text',
  priority: -1000,
  async render(ctx): Promise<AdapterDocument> {
    const { looksLikeText, decodeText } = await import('../core/encoding');
    const bytes = await ctx.source.bytes();
    const pre = document.createElement('pre');
    pre.className = 'dr-raw';
    if (looksLikeText(bytes.subarray(0, 8192))) pre.textContent = decodeText(bytes.subarray(0, 5_000_000));
    else {
      ctx.warn(`Unrecognised binary format${ctx.source.name ? ` (${ctx.source.name})` : ''}: showing a hex dump of the first 64 KiB`);
      const lines: string[] = [];
      const n = Math.min(bytes.length, 65536);
      for (let o = 0; o < n; o += 16) {
        const row = bytes.subarray(o, Math.min(n, o + 16));
        lines.push(`${o.toString(16).padStart(8, '0')}  ${Array.from(row, (b) => b.toString(16).padStart(2, '0')).join(' ').padEnd(47)}  ${Array.from(row, (b) => (b >= 32 && b < 127 ? String.fromCharCode(b) : '.')).join('')}`);
      }
      pre.textContent = lines.join('\n');
    }
    ctx.container.classList.add('dr-scroll');
    ctx.container.append(pre);
    return { pageCount: 1, metadata: { bytes: bytes.length }, destroy() { pre.remove(); } };
  },
};
