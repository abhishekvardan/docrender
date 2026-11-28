// Text & data formats. Every viewer is virtualised and searchable over its model (not just the
// DOM), so multi-hundred-megabyte logs, CSVs and JSON files open quickly.
import type { AdapterDocument, RenderAdapter, RenderContext, SearchHit } from '../../core/types';
import { VirtualList } from '../../core/virtual';
import { runTask } from '../../core/worker';
import { el } from '../../core/paging';
import { parseXml } from '../../core/xml';
import { TreeView, valueNode, xmlNode, type TreeNode } from './tree';

// ---- plain text ------------------------------------------------------------------------------

function lineViewer(ctx: RenderContext, text: string, starts: Uint32Array, opts: { gutter?: boolean; className?: string; decorate?: (line: string, row: HTMLElement) => void } = {}): AdapterDocument {
  const root = ctx.container;
  root.classList.add('dr-scroll');
  const count = starts.length;
  const line = (i: number) => { const a = starts[i], b = i + 1 < count ? starts[i + 1] - 1 : text.length; let s = text.slice(a, b); if (s.endsWith('\r')) s = s.slice(0, -1); return s; };
  let rowH = 20, hit = -1;
  const digits = String(count).length;
  const wrap = el('div', { class: `dr-lines ${opts.className ?? ''}`, role: 'document' });
  const list = new VirtualList(root, {
    count, rowHeight: rowH,
    renderRow: (i) => {
      const r = el('div', { class: `dr-line${i === hit ? ' dr-row-hit' : ''}` });
      if (opts.gutter !== false) r.append(el('span', { class: 'dr-gutter', style: `width:${digits + 1}ch`, 'aria-hidden': 'true' }, String(i + 1)));
      const c = el('span', { class: 'dr-line-text' });
      const s = line(i);
      if (opts.decorate) opts.decorate(s, c); else c.textContent = s.length > 20000 ? s.slice(0, 20000) + ' …' : s;
      r.append(c);
      return r;
    },
  });
  wrap.append(list.el);
  root.append(wrap);
  let lastQ = '';
  return {
    pageCount: 1,
    metadata: { lines: count, characters: text.length },
    setZoom: (z) => { rowH = Math.round(20 * z); wrap.style.fontSize = `${13 * z}px`; list.setRowHeight(rowH); },
    async search(q, o) {
      lastQ = q;
      const hits: SearchHit[] = [];
      const hay = o?.caseSensitive ? text : text.toLowerCase();
      const needle = o?.caseSensitive ? q : q.toLowerCase();
      let li = 0;
      for (let k = hay.indexOf(needle); k >= 0 && hits.length < 10000; k = hay.indexOf(needle, k + needle.length)) {
        while (li + 1 < count && starts[li + 1] <= k) li++;
        hits.push({ index: hits.length, page: 0, excerpt: `${li + 1}: ${line(li).slice(Math.max(0, k - starts[li] - 40), k - starts[li] + q.length + 40)}` });
        (hits[hits.length - 1] as SearchHit & { line: number }).line = li;
      }
      return hits;
    },
    revealHit(h) { hit = (h as SearchHit & { line: number }).line; list.invalidate(); list.scrollToIndex(hit, 'center'); void lastQ; },
    getText: async () => text,
    destroy() { list.destroy(); wrap.remove(); },
  };
}

export const textAdapter: RenderAdapter = {
  id: 'text',
  name: 'Plain text',
  formats: ['txt'],
  fidelity: 'native',
  async render(ctx) {
    const idx = await runTask('lines', { bytes: await ctx.source.bytes() }, { workers: ctx.workers, signal: ctx.signal });
    const doc = lineViewer(ctx, idx.text, idx.starts);
    doc.metadata = { ...doc.metadata, encoding: idx.encoding || 'auto' };
    return doc;
  },
};

// ---- trees (JSON / YAML / XML) ---------------------------------------------------------------

function treeDoc(ctx: RenderContext, roots: TreeNode[], source: string, meta: Record<string, unknown>, sourceClass: string): AdapterDocument {
  const root = ctx.container;
  root.classList.add('dr-scroll');
  const bar = el('div', { class: 'dr-tree-bar', role: 'toolbar' });
  const treeBtn = el('button', { type: 'button', class: 'dr-chip dr-active' }, 'Tree');
  const srcBtn = el('button', { type: 'button', class: 'dr-chip' }, 'Source');
  bar.append(treeBtn, srcBtn);
  root.append(bar);
  const tree = new TreeView(root, roots);
  root.append(tree.el);
  let src: AdapterDocument | undefined;
  const lines = () => { const st: number[] = [0]; for (let i = source.indexOf('\n'); i >= 0; i = source.indexOf('\n', i + 1)) st.push(i + 1); return Uint32Array.from(st); };
  const host = el('div', { class: 'dr-src-host' });
  let mode: 'tree' | 'src' = 'tree';
  const setMode = (m: 'tree' | 'src') => {
    mode = m;
    treeBtn.classList.toggle('dr-active', m === 'tree'); srcBtn.classList.toggle('dr-active', m === 'src');
    tree.el.style.display = m === 'tree' ? '' : 'none';
    if (m === 'src' && !src) {
      // reuse the line viewer within the same scroller
      const fake = { ...ctx, container: root } as RenderContext;
      src = lineViewer(fake, source, lines(), { className: sourceClass });
    }
    const srcEl = root.querySelector<HTMLElement>('.dr-lines');
    if (srcEl) srcEl.style.display = m === 'src' ? '' : 'none';
    root.scrollTop = 0;
  };
  treeBtn.onclick = () => setMode('tree');
  srcBtn.onclick = () => setMode('src');
  void host;
  return {
    pageCount: 1,
    metadata: meta,
    setZoom: (z) => { tree.setZoom(z); src?.setZoom?.(z); },
    async search(q, o) {
      if (mode === 'src' && src?.search) return src.search(q, o);
      return tree.search(q, o?.caseSensitive).map((h, i) => ({ index: i, excerpt: h.excerpt, path: h.path }) as SearchHit);
    },
    revealHit(h) { if (mode === 'src') src?.revealHit?.(h); else tree.reveal((h as SearchHit & { path: string }).path); },
    getText: async () => source,
    destroy() { tree.destroy(); src?.destroy(); bar.remove(); },
  };
}

export const jsonAdapter: RenderAdapter = {
  id: 'json-tree',
  name: 'JSON tree',
  formats: ['json'],
  fidelity: 'native',
  async render(ctx) {
    const text = await ctx.source.text();
    let value: unknown;
    try { value = await runTask('json', { text }, { workers: ctx.workers && text.length > 1_000_000, signal: ctx.signal }); }
    catch (e) {
      // JSON Lines / NDJSON, or JSON with comments (jsonc)
      const linesOk = text.split(/\r?\n/).filter((l) => l.trim());
      try { value = linesOk.map((l) => JSON.parse(l)); ctx.warn('Parsed as JSON Lines (one JSON value per line)'); }
      catch {
        try { value = JSON.parse(text.replace(/\/\*[\s\S]*?\*\/|(^|[^:"\\])\/\/.*$/gm, '$1').replace(/,(\s*[}\]])/g, '$1')); ctx.warn('Parsed as JSON with comments'); }
        catch { throw new Error(`Invalid JSON: ${(e as Error).message}`); }
      }
    }
    return treeDoc(ctx, [valueNode(undefined, value)], text, { bytes: text.length }, 'dr-src-json');
  },
};

export const yamlAdapter: RenderAdapter = {
  id: 'yaml-tree',
  name: 'YAML tree',
  formats: ['yaml'],
  fidelity: 'native',
  async render(ctx) {
    const text = await ctx.source.text();
    const YAML = await import('yaml');
    const docs = YAML.parseAllDocuments(text);
    const roots: TreeNode[] = [];
    docs.forEach((d, i) => {
      for (const err of d.errors) ctx.warn(`YAML: ${err.message}`);
      roots.push(valueNode(docs.length > 1 ? `document ${i + 1}` : undefined, d.toJS({ maxAliasCount: 1000 })));
    });
    return treeDoc(ctx, roots, text, { documents: docs.length }, 'dr-src-yaml');
  },
};

export const xmlAdapter: RenderAdapter = {
  id: 'xml-tree',
  name: 'XML tree',
  formats: ['xml'],
  fidelity: 'native',
  async render(ctx) {
    const text = await ctx.source.text();
    const doc = parseXml(text, { keepWhitespace: true });
    // Well-formedness check with the browser parser for accurate error messages.
    if (typeof DOMParser !== 'undefined') {
      const err = new DOMParser().parseFromString(text, 'application/xml').querySelector('parsererror');
      if (err) ctx.warn(`XML is not well-formed: ${(err.textContent ?? '').split('\n')[0]}`);
    }
    const roots = doc.children.filter((c) => typeof c !== 'string' || c.trim()).map(xmlNode);
    return treeDoc(ctx, roots, text, { bytes: text.length }, 'dr-src-xml');
  },
};

// ---- CSV / TSV ------------------------------------------------------------------------------

export const csvAdapter: RenderAdapter = {
  id: 'csv-grid',
  name: 'Delimited table',
  formats: ['csv', 'tsv'],
  fidelity: 'native',
  async render(ctx) {
    const o = ctx.adapterOptions as { header?: boolean; delimiter?: string; maxRows?: number };
    const res = await runTask('csv', { bytes: await ctx.source.bytes(), delimiter: o.delimiter ?? (ctx.detected.format === 'tsv' ? '\t' : undefined), maxRows: o.maxRows }, { workers: ctx.workers, signal: ctx.signal });
    for (const e of res.errors) ctx.warn(`CSV ${e}`);
    if (res.truncated) ctx.warn(`Only the first ${res.rows.length.toLocaleString()} rows are shown`);
    const rows = res.rows;
    const header = o.header ?? looksLikeHeader(rows);
    const head = header ? rows[0] : undefined;
    const body = header ? rows.slice(1) : rows;
    const cols = Math.max(0, ...rows.slice(0, 1000).map((r) => r.length));
    // Column widths from a sample (chars → px), clamped.
    const widths = Array.from({ length: cols }, (_, c) => Math.min(420, Math.max(60, 8 * Math.max(...rows.slice(0, 300).map((r) => (r[c] ?? '').length), 3) + 16)));
    const numeric = Array.from({ length: cols }, (_, c) => body.slice(0, 200).filter((r) => r[c] !== undefined && r[c] !== '').every((r) => /^-?[\d,.]+%?$|^-?\d+(\.\d+)?e[+-]?\d+$/i.test(r[c].trim())));
    const root = ctx.container;
    root.classList.add('dr-scroll');
    const total = widths.reduce((a, b) => a + b, 0) + 56;
    const mkRow = (cells: string[], i: number | undefined, cls: string) => {
      const r = el('div', { class: cls, style: `width:${total}px`, role: 'row' });
      r.append(el('span', { class: 'dr-grid-idx', role: 'rowheader' }, i === undefined ? '' : String(i + 1)));
      for (let c = 0; c < cols; c++) { const v = cells[c] ?? ''; r.append(el('span', { class: `dr-grid-cell${numeric[c] ? ' dr-num' : ''}`, style: `width:${widths[c]}px`, role: 'cell', title: v.length > 40 ? v : undefined }, v)); }
      return r;
    };
    let hit = -1;
    const headerEl = head ? mkRow(head, undefined, 'dr-grid-row dr-grid-head') : undefined;
    const list = new VirtualList(root, { count: body.length, rowHeight: 26, header: headerEl, renderRow: (i) => { const r = mkRow(body[i], i, 'dr-grid-row'); if (i === hit) r.classList.add('dr-row-hit'); return r; } });
    const wrap = el('div', { class: 'dr-grid', role: 'table', 'aria-rowcount': body.length });
    wrap.append(list.el);
    root.append(wrap);
    return {
      pageCount: 1,
      metadata: { rows: body.length, columns: cols, delimiter: res.delimiter, header },
      setZoom: (z) => { wrap.style.fontSize = `${13 * z}px`; list.setRowHeight(Math.round(26 * z)); },
      async search(q, opt) {
        const n = opt?.caseSensitive ? q : q.toLowerCase();
        const hits: SearchHit[] = [];
        for (let i = 0; i < body.length && hits.length < 10000; i++) {
          const line = body[i].join(' | ');
          if ((opt?.caseSensitive ? line : line.toLowerCase()).includes(n)) hits.push({ index: hits.length, excerpt: `row ${i + 1}: ${line.slice(0, 120)}`, row: i } as SearchHit);
        }
        return hits;
      },
      revealHit(h) { hit = (h as SearchHit & { row: number }).row; list.invalidate(); list.scrollToIndex(hit, 'center'); },
      getText: async () => rows.map((r) => r.join('\t')).join('\n'),
      destroy() { list.destroy(); wrap.remove(); },
    };
  },
};

function looksLikeHeader(rows: string[][]): boolean {
  if (rows.length < 2) return false;
  const [h, ...rest] = rows;
  const isNum = (s: string) => /^-?[\d,.]+$/.test(s.trim()) && s.trim() !== '';
  const headerNums = h.filter(isNum).length;
  const bodyNums = rest.slice(0, 50).reduce((a, r) => a + r.filter(isNum).length, 0) / Math.min(50, rest.length);
  const unique = new Set(h).size === h.length;
  return unique && h.every((c) => c.trim() !== '') && headerNums < Math.max(1, bodyNums);
}
