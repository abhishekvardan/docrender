// @vitest-environment node
// docrender/llm runs without a DOM: these tests use plain Node, as a server would.
import { describe, it, expect } from 'vitest';
import { fixture, hasFixtures } from './helpers';
import { toLLM, readRowsTool, LLM_FORMATS } from '../src/llm/index';
import { rtfToText, htmlToText, jsonTable, budgetText } from '../src/llm/text';
import { tidyText, chartNum } from '../src/llm/shared';

const enc = (s: string) => new TextEncoder().encode(s);
const lineWith = (text: string, ...parts: string[]) => text.split('\n').some((l) => parts.every((p) => l.includes(p)));

describe('llm helpers', () => {
  it('rounds only fractional chart values', () => {
    expect(chartNum(26, 4)).toBe('26');
    expect(chartNum(64.81659933, 4)).toBe('64.82');
    expect(chartNum(64.81659933, 0)).toBe('64.81659933');
    expect(chartNum(null, 4)).toBe('');
  });
  it('collapses repeated lines and blank runs', () => {
    expect(tidyText('a\na\na\n\n\n\nb  ')).toBe('a\n[previous line repeated 2 more times]\n\nb');
  });
  it('reads RTF text, tables and unicode without a DOM', () => {
    const t = rtfToText('{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard Caf\\\'e9 \\u955?x\\par\\trowd A\\cell B\\cell\\row}');
    expect(t).toBe('Café λx\nA\tB');
  });
  it('keeps HTML structure as text', () => {
    const t = htmlToText('<h1>T</h1><p>Hi <a href="https://x.org">there</a></p><ul><li>one</li></ul><table><tr><td>a</td><td>b</td></tr></table><script>x()</script>');
    expect(t).toContain('## T');
    expect(t).toContain('Hi [there](https://x.org)');
    expect(t).toContain('- one');
    expect(t).toContain('a\tb');
    expect(t).not.toContain('x()');
  });
  it('tables JSON records, including wrapped and lightly nested ones', () => {
    expect(jsonTable([{ a: 1, b: { c: 2 }, t: ['x', 'y'] }, { a: 3 }])!.rows).toEqual([['a', 'b.c', 't'], ['1', '2', '["x","y"]'], ['3', '', '']]);
    const w = jsonTable({ count: 2, items: [{ a: 1 }, { a: 2 }] })!;
    expect(w.key).toBe('items');
    expect(w.rest).toBe('{"count":2}');
    expect(jsonTable([{ a: [{ deep: 1 }] }, { a: [] }])).toBeUndefined();
  });
  it('budgets long text and counts log levels', () => {
    const lines = Array.from({ length: 100 }, (_, i) => `${i % 2 ? 'ERROR' : 'INFO'} line ${i + 1}`);
    const b = budgetText(lines.join('\n'), 10);
    expect(b.omitted).toEqual({ from: 7, to: 96 });
    expect(b.text).toContain('INFO 50, ERROR 50');
    expect(b.text.split('\n')).toHaveLength(11);
  });
});

describe('toLLM on small inputs', () => {
  it('turns CSV into a budgeted table that read_rows can page through', async () => {
    const csv = ['id,name,amount', ...Array.from({ length: 200 }, (_, i) => `${i + 1},item ${i + 1},${(i + 1) * 10}`)].join('\n');
    const d = await toLLM({ data: enc(csv), name: 'items.csv' });
    expect(d.format).toBe('csv');
    expect(d.text).toContain('id\tname\tamount');
    expect(d.text).toContain('amount: 10..2000, sum 201000');
    expect(d.omitted).toEqual([{ sheet: 'data', from: 5, to: 199 }]); // header + data rows 2-4 shown, then 200-201
    expect(d.readRows(undefined, 100, 101)).toBe('@100\t99\titem 99\t990\n100\titem 100\t1000');
    expect(d.readRows('data', 1, 1)).toBe('@1\tid\tname\tamount');
  });
  it('minifies JSON that is not a table', async () => {
    const d = await toLLM({ data: enc('{\n  "a": [1, 2],\n  "b": { "c": { "d": true } }\n}'), name: 'x.json' });
    expect(d.text).toBe('# x.json\n{"a":[1,2],"b":{"c":{"d":true}}}');
    expect(() => d.readRows(undefined, 1, 2)).toThrow(/not available/);
  });
  it('caps output with maxChars and says so', async () => {
    const d = await toLLM({ data: enc('x'.repeat(50) + '\n' + 'y'.repeat(50)), name: 'a.txt' }, { maxChars: 70 });
    expect(d.truncated).toBe(true);
    expect(d.text).toMatch(/\[truncated: [\d,]+ more characters not shown\]$/);
  });
  it('rejects formats it cannot read', async () => {
    await expect(toLLM({ data: new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0]), name: 'a.png' })).rejects.toThrow(/does not support image/);
  });
  it('exports a read_rows tool schema', () => {
    expect(readRowsTool.name).toBe('read_rows');
    expect(readRowsTool.input_schema.required).toEqual(['from', 'to']);
    expect(LLM_FORMATS).toContain('docx');
  });
});

describe.runIf(hasFixtures)('toLLM on fixtures', () => {
  it('XLSX: display values, charts, hidden sheets, row budget and read_rows', async () => {
    const d = await toLLM({ data: fixture('py/fy2025-workbook.xlsx'), name: 'wb.xlsx' });
    expect(d.format).toBe('xlsx');
    expect(lineWith(d.text, 'North', '$66M', '-3.6%', '20.3%')).toBe(true);
    expect(d.text).toContain('Saturday, February 14, 2026 9:30 AM');
    expect(d.text).toContain('128 units');
    expect(d.text).toContain('Chart "Quarterly revenue by region" (bar, USD)');
    expect(d.text).toContain('## Hidden (hidden)');
    expect(d.omitted).toEqual([{ sheet: 'Orders', from: 5, to: 4999 }]);
    expect(d.readRows('Orders', 3000, 3000)).toMatch(/^@3000\tSO-102998\t2025-03-20\t/);
    expect(d.tokensEstimate).toBeLessThan(1500);
    const full = await toLLM({ data: fixture('py/fy2025-workbook.xlsx'), name: 'wb.xlsx' }, { maxSheetRows: Infinity });
    expect(full.omitted).toEqual([]);
    expect(full.text).toContain('SO-102998');
  });
  it('PPTX: titles, bullets, tables, chart series and notes', async () => {
    const d = await toLLM({ data: fixture('py/board-deck.pptx'), name: 'deck.pptx' });
    expect(d.text).toContain('## 3. Revenue by quarter');
    expect(d.text).toContain('North: 26 29 28 11');
    expect(d.text).toContain('Mix: 38 27 21 14');
    expect(d.text).toContain('North\t$54.7M\t-2.3%\t29.8%\tAhead');
    expect(d.text).toContain('  - Freight renegotiation');
    expect(d.text).toContain('notes: Welcome everyone.');
    expect(d.text).toMatch(/Orders: 64\.82,165\.5 /);
  });
  it('PDF: headings, tab-separated tables, footer once, page markers', async () => {
    const d = await toLLM({ data: fixture('py/fy2025-report.pdf'), name: 'r.pdf' });
    expect(d.text).toContain('## Chapter 1: Risk');
    expect(d.text).toContain('North\t$84M\t-4.4%');
    expect(d.text).toContain('removed from every page: "Northwind · FY# report (reportlab) Page #"');
    expect(d.text).toContain('[p.12]');
    const noCollapse = await toLLM({ data: fixture('py/fy2025-report.pdf'), name: 'r.pdf' }, { collapseRepeats: false });
    expect(noCollapse.text).not.toContain('[repeats p.');
    expect(noCollapse.text.length).toBeGreaterThan(d.text.length);
  });
  it('DOCX: headings, style-based lists, numbering, tables', async () => {
    const d = await toLLM({ data: fixture('py/annual-review.docx'), name: 'a.docx' });
    expect(d.text).toContain('### 1.1 Highlights');
    expect(d.text).toContain('- Record revenue in the North and East regions');
    expect(d.text).toContain('1. Expand Central distribution');
    expect(d.text).toContain('3. Reduce freight cost per unit by 9%');
    expect(d.text).toContain('North\t84.2\t21.0%\t31.2%\tAhead');
    expect(d.text).toContain('header: Northwind Holdings · FY2025 Annual Review');
  });
  it('legacy DOC/PPT/XLS and ODF/EPUB/RTF formats', async () => {
    for (const f of ['sample.doc', 'sample.ppt', 'sample.xls', 'sample.ods', 'sample.odt', 'sample.odp', 'py/coastal-stories.epub', 'py/field-report.rtf']) {
      const d = await toLLM({ data: fixture(f), name: f.split('/').pop() });
      expect(d.text.length, f).toBeGreaterThan(40);
    }
    const odt = await toLLM({ data: fixture('py/handbook.odt'), name: 'h.odt' });
    expect(odt.text).toContain('Leeds\t2498\t85%\tA. Kim');
    expect(odt.text).toContain('- Confirm inventory counts');
    const epub = await toLLM({ data: fixture('py/coastal-stories.epub'), name: 'c.epub' });
    expect(epub.text).toContain('## Chapter 1: The Harbour');
    expect(epub.text).toContain('[image: Harbour at dusk]');
  });
  it('accepts Node Buffers (fs.readFile) for every format, PDF included', async () => {
    const { readFileSync } = await import('node:fs');
    const { join } = await import('node:path');
    const { FIXTURES } = await import('./helpers');
    for (const f of ['py/fy2025-report.pdf', 'py/fy2025-workbook.xlsx', 'py/annual-review.docx']) {
      const buf = readFileSync(join(FIXTURES, f));
      expect(Buffer.isBuffer(buf)).toBe(true);
      const d = await toLLM({ data: buf, name: f.split('/').pop() });
      expect(d.tokensEstimate, f).toBeGreaterThan(100);
      expect(buf.byteLength, `${f} input not detached`).toBeGreaterThan(0);
    }
  });
  it('wrapped JSON records and long logs are budgeted', async () => {
    const j = await toLLM({ data: fixture('py/orders.json'), name: 'orders.json' });
    expect(j.text).toContain('records: "orders" (5,000)');
    expect(j.omitted[0].sheet).toBe('orders');
    const log = await toLLM({ data: fixture('py/server.log'), name: 'server.log' });
    expect(log.omitted[0].sheet).toBe('lines');
    expect(log.readRows(undefined, 1, 2).split('\n')).toHaveLength(2);
    expect(log.tokensEstimate).toBeLessThan(60_000);
  });
});
