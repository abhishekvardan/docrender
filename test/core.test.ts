import { describe, it, expect } from 'vitest';
import { fixture, fixtureFile, hasFixtures } from './helpers';
import { createSource } from '../src/core/source';
import { detectFormat, sniffText } from '../src/core/detect';
import { ZipArchive, resolvePath, peekLocalEntries } from '../src/core/zip';
import { CompoundFile } from '../src/core/cfb';
import { parseXml, root, kid, kids, attr, textOf, descendants } from '../src/core/xml';
import { detectEncoding, decodeText, looksLikeText } from '../src/core/encoding';
import { AdapterRegistry } from '../src/core/registry';
import { DocumentEngine } from '../src/core/engine';
import type { RenderAdapter } from '../src/core/types';
import { zipSync, strToU8 } from 'fflate';

describe.runIf(hasFixtures)('format detection (fixture corpus)', () => {
  const cases: [string, string, string?][] = [
    ['sample.pdf', 'pdf', 'magic'], ['sample.docx', 'docx', 'container'], ['sample.xlsx', 'xlsx', 'container'], ['sample.pptx', 'pptx', 'container'],
    ['sample.odt', 'odt', 'container'], ['sample.odp', 'odp', 'container'], ['sample.ods', 'ods', 'container'], ['sample.epub', 'epub', 'container'],
    ['sample.doc', 'doc', 'container'], ['sample.xls', 'xls', 'container'], ['sample.ppt', 'ppt', 'container'], ['sample.rtf', 'rtf'],
    ['sample.txt', 'txt'], ['sample.md', 'md'], ['sample.json', 'json'], ['sample.xml', 'xml'], ['sample.csv', 'csv'], ['sample.tsv', 'tsv'],
    ['sample.yaml', 'yaml'], ['sample.html', 'html'], ['sample.png', 'image', 'magic'], ['sample.svg', 'image'],
  ];
  for (const [file, format, via] of cases) {
    it(`${file} → ${format}`, async () => {
      const d = await detectFormat(createSource(fixtureFile(file)));
      expect(d.format).toBe(format);
      if (via) expect(d.via).toBe(via);
    });
  }
  it('detects without a file name (content only) for binary containers', async () => {
    for (const [file, format] of [['sample.docx', 'docx'], ['sample.pptx', 'pptx'], ['sample.xlsx', 'xlsx'], ['sample.doc', 'doc'], ['sample.ppt', 'ppt'], ['sample.epub', 'epub'], ['sample.pdf', 'pdf'], ['sample.rtf', 'rtf'], ['sample.json', 'json']] as const) {
      expect((await detectFormat(createSource(fixture(file)))).format, file).toBe(format);
    }
  });
  it('does not trust a wrong extension over magic bytes', async () => {
    const d = await detectFormat(createSource({ data: fixture('sample.pdf'), name: 'report.docx' }));
    expect(d.format).toBe('pdf');
  });
  it('honours an explicit override', async () => {
    expect((await detectFormat(createSource(fixture('sample.txt')), 'md')).format).toBe('md');
  });
});

describe('text sniffing', () => {
  it('recognises formats from content', () => {
    expect(sniffText('{"a": [1, 2]}')?.format).toBe('json');
    expect(sniffText('<?xml version="1.0"?><a/>')?.format).toBe('xml');
    expect(sniffText('{\\rtf1\\ansi hello}')?.format).toBe('rtf');
    expect(sniffText('<!doctype html><html></html>')?.format).toBe('html');
    expect(sniffText('a,b,c\n1,2,3\n4,5,6\n')?.format).toBe('csv');
    expect(sniffText('a\tb\n1\t2\n3\t4\n')?.format).toBe('tsv');
    expect(sniffText('# Title\n\nSome **bold** text\n- item\n')?.format).toBe('md');
    expect(sniffText('name: x\nlist:\n  - a\n  - b\n')?.format).toBe('yaml');
    expect(sniffText('just some words')).toBeUndefined();
  });
});

describe('sources', () => {
  it('reads ArrayBuffer, typed arrays (with offset), Blob and File', async () => {
    const bytes = new Uint8Array([0, 1, 2, 3, 4, 5]);
    expect(Array.from(await createSource(bytes.buffer).bytes())).toEqual([0, 1, 2, 3, 4, 5]);
    expect(Array.from(await createSource(bytes.subarray(2, 4)).bytes())).toEqual([2, 3]);
    expect(Array.from(await createSource(new Blob([bytes])).bytes())).toEqual([0, 1, 2, 3, 4, 5]);
    const f = createSource(new File([bytes], 'x.bin'));
    expect(f.name).toBe('x.bin');
    expect(f.size).toBe(6);
  });
  it('fetches URLs with progress and caches the body', async () => {
    const body = strToU8('hello world');
    let calls = 0;
    const orig = globalThis.fetch;
    globalThis.fetch = (async () => { calls++; return new Response(body, { status: 200, headers: { 'content-type': 'text/plain', 'content-length': String(body.length) } }); }) as typeof fetch;
    try {
      const progress: number[] = [];
      const s = createSource('https://example.test/files/notes.txt', { onProgress: (p) => progress.push(p.loaded ?? 0) });
      expect(s.name).toBe('notes.txt');
      expect(await s.text()).toBe('hello world');
      await s.bytes();
      expect(calls).toBe(1);
      expect(progress.at(-1)).toBe(body.length);
      expect(s.mimeType).toBe('text/plain');
    } finally { globalThis.fetch = orig; }
  });
  it('reports HTTP errors', async () => {
    const orig = globalThis.fetch;
    globalThis.fetch = (async () => new Response('nope', { status: 404 })) as typeof fetch;
    try { await expect(createSource('https://example.test/missing.pdf').bytes()).rejects.toThrow(/404/); }
    finally { globalThis.fetch = orig; }
  });
  // Regression: Chromium stitched the cached 64 KiB ranged sniff into the later full download and
  // returned a 200 with a truncated body (Tornado/Streamlit static serving). Every ZIP format failed.
  it('keeps ranged sniffs out of the HTTP cache and refetches a truncated body', async () => {
    const full = new Uint8Array(100_000).map((_, i) => i % 251);
    const seen: (RequestCache | undefined)[] = [];
    let fulls = 0;
    const orig = globalThis.fetch;
    globalThis.fetch = (async (_u: RequestInfo | URL, init?: RequestInit) => {
      const range = (init?.headers as Record<string, string> | undefined)?.Range;
      seen.push(init?.cache);
      if (range) return new Response(full.slice(0, 65536), { status: 206, headers: { 'content-range': 'bytes 0-65535/100000' } });
      fulls++;
      return new Response(fulls === 1 ? full.slice(0, 78_000) : full, { status: 200 });   // first full fetch is corrupt
    }) as typeof fetch;
    try {
      const src = createSource('https://example.test/deck.pptx');
      expect((await src.head()).byteLength).toBe(65536);
      const bytes = await src.bytes();
      expect(bytes.byteLength).toBe(100_000);
      expect(bytes[99_999]).toBe(99_999 % 251);
      expect(seen).toEqual(['no-store', undefined, 'reload']);
    } finally { globalThis.fetch = orig; }
  });
  it('rejects a body that stays truncated instead of parsing corrupt bytes', async () => {
    const orig = globalThis.fetch;
    globalThis.fetch = (async (_u: RequestInfo | URL, init?: RequestInit) => (init?.headers as Record<string, string> | undefined)?.Range
      ? new Response(new Uint8Array(10), { status: 206, headers: { 'content-range': 'bytes 0-9/5000' } })
      : new Response(new Uint8Array(4000), { status: 200 })) as typeof fetch;
    try {
      const src = createSource('https://example.test/a.xlsx');
      await src.head();
      await expect(src.bytes()).rejects.toThrow(/Incomplete download.*4000 of 5000/);
    } finally { globalThis.fetch = orig; }
  });
});

describe('ZIP reader', () => {
  const z = zipSync({ 'a.txt': strToU8('alpha'), 'dir/B.xml': strToU8('<b/>'), 'stored.bin': [new Uint8Array([1, 2, 3]), { level: 0 }] } as never);
  it('lists entries and inflates on demand', () => {
    const a = new ZipArchive(z);
    expect(a.names().sort()).toEqual(['a.txt', 'dir/B.xml', 'stored.bin']);
    expect(a.text('a.txt')).toBe('alpha');
    expect(a.text('/DIR/b.xml')).toBe('<b/>'); // case-insensitive, leading slash
    expect(Array.from(a.bytes('stored.bin')!)).toEqual([1, 2, 3]);
    expect(a.bytes('missing')).toBeUndefined();
  });
  it('peeks local headers', () => { expect(peekLocalEntries(z).map((e) => e.name)).toContain('a.txt'); });
  it('rejects non-zip data', () => { expect(() => new ZipArchive(new Uint8Array(100))).toThrow(); });
  it('resolves relative part paths', () => {
    expect(resolvePath('ppt/slides/slide1.xml', '../media/image1.png')).toBe('ppt/media/image1.png');
    expect(resolvePath('word/document.xml', 'media/a.png')).toBe('word/media/a.png');
    expect(resolvePath('xl/workbook.xml', '/xl/styles.xml')).toBe('xl/styles.xml');
  });
});

describe.runIf(hasFixtures)('CFB reader', () => {
  it('reads streams from .doc (mini-stream + regular)', () => {
    const c = new CompoundFile(fixture('sample.doc'));
    expect(c.streamNames()).toEqual(expect.arrayContaining(['WordDocument', '1Table']));
    expect(c.stream('WordDocument')!.byteLength).toBe(4096);
    expect(c.stream('1Table')!.byteLength).toBe(256); // < 4096 → mini stream
  });
  it('reads SheetJS-written BIFF8 workbooks', () => { expect(new CompoundFile(fixture('sample.xls')).streamNames().map((s) => s.toLowerCase())).toContain('workbook'); });
});

describe('XML parser', () => {
  it('parses elements, attributes, entities, CDATA, comments', () => {
    const d = parseXml('<?xml version="1.0"?><!-- c --><a:root xmlns:a="x" k="1 &amp; 2"><a:b>t&lt;1&#x41;</a:b><c/><![CDATA[<raw>]]></a:root>');
    const r = root(d)!;
    expect(r.local).toBe('root');
    expect(attr(r, 'k')).toBe('1 & 2');
    expect(textOf(kid(r, 'b'))).toBe('t<1A');
    expect(kids(r).map((k) => k.local)).toEqual(['b', 'c']);
    expect(r.children.includes('<raw>')).toBe(true);
  });
  it('keeps significant whitespace in text runs', () => {
    const d = parseXml('<p><r><t xml:space="preserve"> a </t></r> <r><t>b</t></r></p>');
    expect(descendants(d, 't').map(textOf)).toEqual([' a ', 'b']);
  });
  it('tolerates DOCTYPE with internal subset', () => {
    expect(root(parseXml('<!DOCTYPE x [<!ENTITY e "v">]><x>1</x>'))!.local).toBe('x');
  });
});

describe('encoding detection', () => {
  it('detects BOMs, UTF-8, UTF-16 and falls back to 1252', () => {
    expect(detectEncoding(new Uint8Array([0xef, 0xbb, 0xbf, 0x41]))).toBe('utf-8');
    expect(detectEncoding(new Uint8Array([0xff, 0xfe, 0x41, 0]))).toBe('utf-16le');
    expect(detectEncoding(strToU8('café ✓'))).toBe('utf-8');
    expect(detectEncoding(new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x20, 0x61]))).toBe('windows-1252');
    const u16 = new Uint8Array([0x68, 0, 0x69, 0, 0x20, 0, 0x74, 0, 0x68, 0, 0x65, 0, 0x72, 0, 0x65, 0, 0x21, 0, 0x21, 0]);
    expect(detectEncoding(u16)).toBe('utf-16le');
    expect(decodeText(new Uint8Array([0x63, 0x61, 0x66, 0xe9]))).toBe('café');
  });
  it('classifies binary vs text', () => {
    expect(looksLikeText(strToU8('hello\nworld'))).toBe(true);
    expect(looksLikeText(new Uint8Array([0, 1, 2, 3, 0, 0]))).toBe(false);
  });
});

describe('registry & engine', () => {
  const ok = (id: string, fidelity: RenderAdapter['fidelity'], priority = 0): RenderAdapter => ({ id, name: id, formats: ['txt'], fidelity, priority, async render(ctx) { ctx.container.textContent = `rendered by ${id}`; return { pageCount: 1, destroy() {} }; } });
  it('orders candidates by fidelity, then priority, with catch-alls last', () => {
    const r = new AdapterRegistry();
    r.register(ok('a-text', 'text')).register(ok('b-native', 'native')).register(ok('c-native-hi', 'native', 5)).register({ ...ok('any', 'high'), formats: ['*'] });
    expect(r.candidates('txt').map((x) => x.id)).toEqual(['c-native-hi', 'b-native', 'a-text', 'any']);
    expect(r.candidates('txt', { minFidelity: 'native' }).map((x) => x.id)).toEqual(['c-native-hi', 'b-native']);
    expect(r.candidates('txt', { prefer: 'a-text' })[0].id).toBe('a-text');
  });
  it('falls back to the next adapter when one fails or declines', async () => {
    const r = new AdapterRegistry();
    r.register({ ...ok('broken', 'native', 10), async render() { throw new Error('boom'); } });
    r.register({ ...ok('declines', 'native', 5), canRender: () => 'not for me' });
    r.register(ok('works', 'high'));
    const el = document.createElement('div');
    const warnings: string[] = [];
    const doc = await new DocumentEngine(r).render(el, new Blob(['hello'], { type: 'text/plain' }), { format: 'txt', onWarning: (w) => warnings.push(w) });
    expect(doc.adapter.id).toBe('works');
    expect(doc.fallbacks.map((f) => f.adapter)).toEqual(['broken', 'declines']);
    expect(doc.fallbacks[0].reason).toBe('boom');
    expect(warnings.join()).toMatch(/after broken: boom; declines: not for me/);
    expect(el.textContent).toContain('rendered by works');
    doc.destroy();
    expect(el.textContent).toBe('');
  });
  it('throws UNSUPPORTED_FORMAT when nothing can render', async () => {
    const e = await new DocumentEngine(new AdapterRegistry()).render(document.createElement('div'), new Uint8Array([1, 2, 3]), { format: 'nope' }).catch((x) => x);
    expect(e.code).toBe('UNSUPPORTED_FORMAT');
  });
  it('aggregates errors when every adapter fails', async () => {
    const r = new AdapterRegistry().register({ ...ok('x', 'native'), async render() { throw new Error('bad'); } });
    const e = await new DocumentEngine(r).render(document.createElement('div'), new Blob(['x']), { format: 'txt' }).catch((x) => x);
    expect(e.code).toBe('RENDER_FAILED');
    expect(e.message).toMatch(/x → bad/);
  });
  it('provides generic paging, zoom and DOM search for minimal adapters', async () => {
    const r = new AdapterRegistry().register(ok('min', 'native'));
    const host = document.createElement('div');
    const doc = await new DocumentEngine(r).render(host, new Blob(['x']), { format: 'txt' });
    expect(doc.pageCount).toBe(1);
    await doc.setZoom(1.5);
    expect(doc.zoom).toBe(1.5);
    const hits = await doc.search('rendered');
    expect(hits.length).toBe(1);
    expect(await doc.getText()).toContain('rendered by min');
    doc.destroy();
  });
});
