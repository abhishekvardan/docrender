// Parser-level and DOM-level tests for every format adapter (happy-dom; canvas-based PDF
// rendering is covered by the Playwright visual suite).
import { describe, it, expect, afterEach } from 'vitest';
import { fixture, fixtureFile, hasFixtures } from './helpers';
import { parseXlsx, decodeRef, colName, colWidthPx, chartResolver } from '../src/adapters/sheet/xlsx-parse';
import { parseChart, renderChartSvg } from '../src/adapters/ooxml/chart';
import { inlineCharts, contextualStyles } from '../src/adapters/docx';
import { builtinTableStyle } from '../src/adapters/ooxml/table-styles';
import type { SheetModel } from '../src/adapters/sheet/model';
import { rtfToHtml } from '../src/adapters/rtf';
import { extractDocText, cleanWordText, extractPptText } from '../src/adapters/legacy';
import { CompoundFile } from '../src/core/cfb';
import { ZipArchive } from '../src/core/zip';
import { PptxPackage, slideInfo, renderSlide } from '../src/adapters/pptx/index';
import { presetGeometry, customGeometry } from '../src/adapters/ooxml/geometry';
import { resolveColor, applyTint, DEFAULT_THEME, sheetColor } from '../src/adapters/ooxml/color';
import { parseXml, root } from '../src/core/xml';
import { lengthPx } from '../src/adapters/odf';
import { createRegistry } from '../src/index';
import { DocumentEngine } from '../src/core/engine';
import type { RenderedDocument } from '../src/core/types';

describe('cell references', () => {
  it('encodes and decodes A1 references and widths', () => {
    expect(decodeRef('A1')).toEqual({ r: 0, c: 0 });
    expect(decodeRef('$AB$12')).toEqual({ r: 11, c: 27 });
    expect(colName(0)).toBe('A'); expect(colName(25)).toBe('Z'); expect(colName(26)).toBe('AA'); expect(colName(16383)).toBe('XFD');
    expect(colWidthPx(8.43)).toBe(59); expect(colWidthPx(9.140625)).toBe(64);
  });
});

describe('colours', () => {
  it('applies DrawingML transforms and SpreadsheetML tints', () => {
    const n = root(parseXml('<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>'))!;
    expect(resolveColor(n, DEFAULT_THEME)!.hex).toBe('2F5597');
    const alpha = root(parseXml('<a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr>'))!;
    expect(resolveColor(alpha, DEFAULT_THEME)).toEqual({ hex: 'FF0000', alpha: 0.5 });
    expect(applyTint('4472C4', 0.8)).toBe('DAE3F3');
    expect(sheetColor(root(parseXml('<color theme="4" tint="0.79998168889431442"/>')), DEFAULT_THEME)).toBe('#DAE3F3');
    expect(sheetColor(root(parseXml('<color indexed="10"/>')), DEFAULT_THEME)).toBe('#FF0000');
  });
});

describe('geometry', () => {
  it('builds preset and custom paths', () => {
    expect(presetGeometry('rect', 10, 5)![0].d).toBe('M0,0H10V5H0Z');
    expect(presetGeometry('ellipse', 10, 10)![0].d).toMatch(/^M0,5A5,5/);
    expect(presetGeometry('rightArrow', 100, 50)![0].d).toMatch(/^M/);
    expect(presetGeometry('nonexistentShape', 1, 1)).toBeUndefined();
    const cust = root(parseXml('<a:custGeom><a:avLst/><a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="half" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>'))!;
    // guide values are in shape space; path coordinates scale by shape/path size (as LibreOffice does)
    expect(customGeometry(cust, 200, 50)[0].d).toBe('M0,0L200,50Z');
  });
});

describe('charts', () => {
  const xml = '<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:ser><c:tx><c:v>A</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>x</c:v></c:pt><c:pt idx="1"><c:v>y</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart><c:lineChart><c:grouping val="standard"/><c:ser><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart><c:surface3DChart/></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>';
  it('parses combo charts from cached values and reports unsupported plots', () => {
    const m = parseChart(xml);
    expect(m.title).toBe('Sales');
    expect(m.categories).toEqual(['x', 'y']);
    expect(m.plots.map((p) => `${p.kind}:${p.grouping}`)).toEqual(['bar:stacked', 'line:standard']);
    expect(m.plots[0].series[0].values).toEqual([3, 5]);
    expect(m.unsupported).toEqual(['surface3DChart']);
    const svg = renderChartSvg(m, 400, 300);
    expect(svg).toMatch(/^<svg/);
    expect(svg).toContain('Sales');
    expect((svg.match(/<rect/g) ?? []).length).toBeGreaterThanOrEqual(2);
  });
});

describe('XLSX text formats', () => {
  it('applies @ text sections to inline and formula strings, not only shared strings', async () => {
    const { zipSync, strToU8 } = await import('fflate');
    const xml = (s: string) => strToU8(`<?xml version="1.0" encoding="UTF-8"?>${s}`);
    const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const bytes = zipSync({
      '[Content_Types].xml': xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
      '_rels/.rels': xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
      'xl/workbook.xml': xml(`<workbook ${ns}><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`),
      'xl/styles.xml': xml(`<styleSheet ${ns}><numFmts count="1"><numFmt numFmtId="164" formatCode="@&quot; units&quot;"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`),
      'xl/worksheets/sheet1.xml': xml(`<worksheet ${ns}><sheetData><row r="1"><c r="A1" t="inlineStr" s="1"><is><t>128</t></is></c><c r="B1" t="str" s="1"><f>"64"</f><v>64</v></c></row></sheetData></worksheet>`),
    });
    const row = parseXlsx(bytes).sheets[0].rows[0];
    expect(row[0].text).toBe('128 units');
    expect(row[1].text).toBe('64 units');
  });
});

describe.runIf(hasFixtures)('XLSX parser', () => {
  const wb = parseXlsx(fixture('sample.xlsx'));
  const s = wb.sheets[0];
  it('reads sheets, visibility and frozen panes', () => {
    expect(wb.sheets.map((x) => x.name)).toEqual(['Summary', 'Data (50k rows)', 'Hidden']);
    expect(wb.sheets[2].hidden).toBe(true);
    expect(s.frozen).toEqual({ rows: 2, cols: 0 });
    expect(wb.sheets[1].frozen).toEqual({ rows: 1, cols: 1 });
    expect(wb.sheets[1].rowCount).toBe(50001);
    expect(s.tabColor).toBe('#1F4E79');
  });
  it('formats values with number formats', () => {
    expect(s.rows[2][2].text).toBe('$48,250.50');
    expect(s.rows[2][3].text).toBe('18.20%');
    expect(s.rows[2][4].text).toBe('2025-12-31');
    expect(s.rows[4][1].text).toBe('-40');
    expect(s.rows[4][1].color).toBe('#ff0000');
    expect(s.rows[6][2].f).toBe('SUM(C3:C6)');
    expect(s.rows[11][0].text).toBe('TRUE');
    expect(s.rows[11][1].text).toBe('#DIV/0!');
  });
  it('keeps styles, rich text, merges, sizes, links, drawings, conditional formats', () => {
    const hdr = wb.styles[s.rows[1][0].s];
    expect(hdr.fill).toBe('#1F4E79');
    expect(hdr.font).toMatchObject({ bold: true, color: '#FFFFFF' });
    expect(hdr.border?.l?.style).toBe('thin');
    expect(hdr.align?.h).toBe('center');
    expect(wb.styles[s.rows[2][3].s].fill).toBe('#DAE3F3');
    expect(wb.styles[s.rows[2][5].s].align?.wrap).toBe(true);
    expect(wb.styles[s.rows[10][0].s].align?.rotation).toBe(45);
    expect(s.rows[10][1].rich?.map((r) => r.text)).toEqual(['Rich ', 'inline', ' text']);
    expect(s.rows[10][1].rich?.[1].font).toMatchObject({ bold: true, color: '#C00000' });
    expect(s.merges).toContainEqual({ r1: 0, c1: 0, r2: 0, c2: 5 });
    expect(s.colWidths[0]).toBe(colWidthPx(18));
    expect(s.rowHeights[0]).toBe(40);
    expect(s.rows[11][2].link).toBe('https://example.org/sales');
    expect(s.drawings.map((d) => d.kind).sort()).toEqual(['chart', 'image']);
    expect(s.drawings.find((d) => d.kind === 'chart')!.chart!.title).toBe('Revenue by region');
    expect(s.conditional.map((c) => c.type)).toEqual(['cellIs', 'colorScale']);
    expect(s.conditional[0].dxf?.fill).toBe('#FFC7CE');
  });
});

describe.runIf(hasFixtures)('DOCX chart pre-rendering', () => {
  it('replaces chart drawings with SVG pictures', () => {
    const r = inlineCharts(fixture('sample.docx'))!;
    expect(r.count).toBe(1);
    const z = new ZipArchive(r.bytes);
    expect(z.text('word/media/docrender-chart-1.svg')).toContain('Budget by quarter');
    expect(z.text('word/document.xml')).toContain('rIdDocrenderChart1');
    expect(z.text('word/_rels/document.xml.rels')).toContain('docrender-chart-1.svg');
  });
});

describe('RTF', () => {
  it('decodes formatting, code pages, unicode, tables, links and page breaks', () => {
    const src = String.raw`{\rtf1\ansi\ansicpg1252{\fonttbl{\f0 Arial;}}{\colortbl;\red255\green0\blue0;}\f0\fs24 A {\b bold} {\cf1 red} caf\'e9 \U8364? {\field{\*\fldinst HYPERLINK "https://x.test"}{\fldrslt link}} after\par
\trowd\cellx1000\cellx2000\pard\intbl c1\cell c2\cell\row\pard next\page second\par}`.replace(/\\U(\d+)/g, '\\u$1'); // esbuild cooks \uXXXX inside String.raw
    const { pages } = rtfToHtml(src);
    expect(pages.length).toBe(2);
    const html = pages[0].innerHTML;
    expect(pages[0].textContent).toContain('café €');
    expect(html).toMatch(/font-weight:\s*700/);
    expect(html).toContain('rgb(255, 0, 0)');
    const a = pages[0].querySelector('a')!;
    expect(a.getAttribute('href')).toBe('https://x.test');
    expect(a.textContent).toBe('link');
    expect(a.parentElement!.textContent).toContain('after'); // link ends with its field group
    expect(Array.from(pages[0].querySelectorAll('td')).map((t) => t.textContent)).toEqual(['c1', 'c2']);
    expect(pages[1].textContent).toContain('second');
  });
  it.runIf(hasFixtures)('renders the fixture', () => {
    const { pages, meta } = rtfToHtml(new TextDecoder('latin1').decode(fixture('sample.rtf')));
    expect(meta.title).toBe('RTF fixture');
    expect(pages.length).toBe(2);
    expect(pages[0].querySelectorAll('img').length).toBe(1);
    expect(pages[0].textContent).toContain('Unicode: €uro, café');
    expect(pages[0].textContent).toContain('日本');
  });
});

describe.runIf(hasFixtures)('legacy binary Office', () => {
  it('recovers Word 97 text from compressed and Unicode pieces, dropping field codes', () => {
    const t = cleanWordText(extractDocText(new CompoundFile(fixture('sample.doc'))).text);
    expect(t).toContain('Legacy Word Document');
    expect(t).toContain('Café prices: 5€');
    expect(t).toContain('Example link');
    expect(t).not.toContain('HYPERLINK');
    expect(t).toContain('Ünïcödé — ✓ 日本語');
    expect(t).toContain('\f');
  });
  it('recovers PowerPoint 97 slides, titles, bodies and notes', () => {
    const slides = extractPptText(new CompoundFile(fixture('sample.ppt')));
    expect(slides.length).toBe(3);
    expect(slides[0].title).toEqual(['Legacy Presentation']);
    expect(slides[1].body.join('\n')).toContain('Searchable needle phrase');
    expect(slides[0].notes).toEqual(['Notes for slide one']);
  });
});

describe.runIf(hasFixtures)('PPTX package', () => {
  const pkg = new PptxPackage(new ZipArchive(fixture('sample.pptx')));
  it('resolves slides, layouts, masters, theme, notes, timing and transitions', () => {
    expect(pkg.slidePaths.length).toBe(4);
    expect(pkg.size.w).toBeCloseTo(1280, 0);
    const s1 = slideInfo(pkg, 0);
    expect(s1.layout && s1.master).toBeTruthy();
    expect(s1.notes).toContain('Speaker notes');
    const s2 = slideInfo(pkg, 1);
    expect(s2.transition?.type).toBe('fade');
    expect(s2.timing.steps.length).toBe(4);
    expect(s2.timing.steps[0][0]).toMatchObject({ cls: 'entr', preset: 10, para: [0, 0] });
    expect(slideInfo(pkg, 2).transition).toMatchObject({ type: 'push', dir: 'u' });
  });
  it('renders slide DOM with shapes, text, charts, tables and images', () => {
    const warns: string[] = [];
    const media = (p: string) => `blob:test/${p}`;
    const s2 = renderSlide(pkg, slideInfo(pkg, 1), media, (w) => warns.push(w));
    expect(s2.textContent).toContain('Why native rendering?');
    expect(s2.querySelectorAll('.dr-sp svg path').length).toBeGreaterThan(3);
    expect(s2.querySelectorAll('.dr-bullet').length).toBeGreaterThanOrEqual(3);
    const s3 = renderSlide(pkg, slideInfo(pkg, 2), media, () => {});
    expect(s3.querySelectorAll('.dr-chart svg').length).toBe(2);
    const s4 = renderSlide(pkg, slideInfo(pkg, 3), media, () => {});
    expect(s4.querySelectorAll('table.dr-table td').length).toBeGreaterThan(8);
    expect(s4.querySelector('td[colspan="3"]')).toBeTruthy();
    expect(s4.querySelectorAll('.dr-pic image').length).toBe(2);
    expect(s4.querySelector('.dr-pic clipPath')).toBeTruthy(); // rounded image is clipped
  });
});

describe('sanitiser verification (defence in depth)', async () => {
  const { verifySanitized } = await import('../src/adapters/rich');
  it('rejects executable markup that survived a sanitiser', () => {
    expect(verifySanitized('<p>ok</p><a href="https://x">x</a><img src="data:image/png;base64,AA">')).toBeDefined();
    expect(verifySanitized('<script>alert(1)</script>')).toBeUndefined();
    expect(verifySanitized('<img src=x onerror="alert(1)">')).toBeUndefined();
    expect(verifySanitized('<a href=" javascript:alert(1)">x</a>')).toBeUndefined();
    expect(verifySanitized('<iframe src="https://x"></iframe>')).toBeUndefined();
    expect(verifySanitized('<a href="data:text/html,<script>">x</a>')).toBeUndefined();
  });
});

describe('ODF units', () => {
  it('converts lengths', () => {
    expect(lengthPx('2.54cm')).toBeCloseTo(96); expect(lengthPx('1in')).toBe(96); expect(lengthPx('72pt')).toBe(96); expect(lengthPx('10mm')).toBeCloseTo(37.8, 1);
  });
});

// ---- end-to-end through the public registry (DOM) ---------------------------------------
describe.runIf(hasFixtures)('rendering through the engine', () => {
  let doc: RenderedDocument | undefined;
  afterEach(() => { doc?.destroy(); doc = undefined; });
  const render = async (file: string, opts: Parameters<DocumentEngine['render']>[2] = {}) => {
    const host = document.createElement('div');
    host.style.cssText = 'width:1000px;height:800px';
    document.body.append(host);
    doc = await new DocumentEngine(createRegistry()).render(host, fixtureFile(file), { workers: false, ...opts });
    return { host, doc };
  };
  const cases: [string, string, string, number?][] = [
    ['sample.txt', 'text', 'native'], ['sample.md', 'markdown-it', 'native'], ['sample.json', 'json-tree', 'native'], ['sample.yaml', 'yaml-tree', 'native'],
    ['sample.xml', 'xml-tree', 'native'], ['sample.csv', 'csv-grid', 'native'], ['sample.tsv', 'csv-grid', 'native'], ['sample.rtf', 'docrender-rtf', 'high', 2],
    ['sample.odt', 'docrender-odt', 'high', 3], ['sample.odp', 'docrender-odp', 'high', 3], ['sample.pptx', 'docrender-pptx', 'high', 4], ['sample.xlsx', 'docrender-xlsx', 'high', 2],
    ['sample.xls', 'sheetjs', 'structural', 2], ['sample.ods', 'sheetjs', 'structural', 2], ['sample.doc', 'legacy-doc-text', 'text', 2], ['sample.ppt', 'legacy-ppt-text', 'text', 3],
    ['unknown.bin', 'raw', 'text'],
  ];
  for (const [file, adapter, fidelity, pages] of cases) {
    it(`${file} → ${adapter} (${fidelity})`, async () => {
      const { doc } = await render(file);
      expect(doc.adapter.id).toBe(adapter);
      expect(doc.adapter.fidelity).toBe(fidelity);
      if (pages) expect(doc.pageCount).toBe(pages);
    });
  }
  it('model-level search reaches virtualised content (200k-line log)', async () => {
    const { doc } = await render('large.log');
    expect(doc.metadata.lines).toBe(200000);
    const hits = await doc.search('needle-at-150000');
    expect(hits.length).toBe(1);
    expect(hits[0].excerpt).toMatch(/^150001:/);
  });
  it('searches spreadsheets across sheets and reveals the cell', async () => {
    const { doc } = await render('sample.xlsx');
    const hits = await doc.search('Item 49999');
    expect(hits[0].excerpt).toContain('Data (50k rows)!B50000');
    doc.revealHit(hits[0]);
    expect(doc.page).toBe(1);
  });
  it('sanitises markdown (no script, no event handlers)', async () => {
    const { host } = await render('sample.md');
    expect(host.querySelector('script')).toBeNull();
    expect(host.querySelector('[onerror],[onload],[onclick]')).toBeNull();
    expect(host.querySelectorAll('input[type=checkbox]').length).toBe(2);
    expect(host.querySelector('table')).toBeTruthy();
  });
  it('JSON tree search finds collapsed nodes and the source view toggles', async () => {
    const { host, doc } = await render('sample.json');
    const hits = await doc.search('needle');
    expect(hits.length).toBe(1);
    doc.revealHit(hits[0]);
    (host.querySelectorAll('.dr-chip')[1] as HTMLButtonElement).click();
    expect(host.querySelector('.dr-lines')).toBeTruthy();
  });
  it('CSV detects the header, delimiter and numeric columns', async () => {
    const { doc, host } = await render('sample.csv');
    expect(doc.metadata).toMatchObject({ header: true, delimiter: ',', columns: 5, rows: 2004 });
    expect(host.querySelector('.dr-grid-head')!.textContent).toContain('amount');
  });
  it('honours minFidelity (refuses text-only recovery)', async () => {
    const e = await render('sample.doc', { minFidelity: 'high' }).catch((x) => x);
    expect(String(e.message)).toMatch(/conversionEndpoint|No adapter|Could not render/);
  });
  it('uses the conversion endpoint for legacy formats when configured', async () => {
    const orig = globalThis.fetch;
    let posted: FormData | undefined;
    globalThis.fetch = (async (_u: RequestInfo | URL, init?: RequestInit) => { posted = init?.body as FormData; return new Response('not a pdf', { status: 200 }); }) as typeof fetch;
    try {
      const { doc } = await render('sample.doc', { conversionEndpoint: '/convert' });
      // The fake service returns garbage → the engine falls back to text recovery, recording why.
      expect(posted?.get('format')).toBe('doc');
      expect(doc.fallbacks[0]).toMatchObject({ adapter: 'conversion', reason: 'Conversion service did not return a PDF' });
      expect(doc.adapter.id).toBe('legacy-doc-text');
    } finally { globalThis.fetch = orig; }
  });
});

// Regressions found by rendering files from other producers (python-docx, openpyxl, python-pptx)
// through the Streamlit demo (apps/streamlit).
describe('real-world producer regressions', () => {
  const sheet = (name: string, rows: SheetModel['rows']) => ({ name, rows } as unknown as SheetModel);
  const CHART = (ser: string) => `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${ser}</c:barChart><c:valAx/></c:plotArea></c:chart></c:chartSpace>`;

  it('resolves chart series from cells when the producer wrote no value cache (openpyxl, XlsxWriter)', () => {
    const sheets = [
      sheet('Summary', { 3: { 1: { v: 'Q1', t: 's', text: 'Q1', s: 0 } }, 4: { 0: { v: 'North', t: 's', text: 'North', s: 0 }, 1: { v: 10, t: 'n', text: '10', s: 0 } }, 5: { 0: { v: 'South', t: 's', text: 'South', s: 0 }, 1: { v: 25.5, t: 'n', text: '25.5', s: 0 } } }),
      sheet("Q1 'data'", { 0: { 0: { v: 7, t: 'n', text: '7', s: 0 } } }),
    ];
    const resolve = chartResolver(sheets);
    expect(resolve('Summary!$B$5:$B$6')).toEqual({ nums: [10, 25.5], strs: ['10', '25.5'] });
    expect(resolve("'Q1 ''data'''!$A$1")?.nums).toEqual([7]);
    expect(resolve('(Summary!$B$5,Summary!$B$6)')?.nums).toEqual([10, 25.5]);
    expect(resolve('Missing!$A$1')).toBeUndefined();
    const xml = CHART('<c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>Summary!$B$4</c:f></c:strRef></c:tx><c:cat><c:numRef><c:f>Summary!$A$5:$A$6</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>Summary!$B$5:$B$6</c:f></c:numRef></c:val></c:ser>');
    const m = parseChart(xml, DEFAULT_THEME, resolve);
    expect(m.plots[0].series[0]).toMatchObject({ name: 'Q1', values: [10, 25.5] });
    expect(m.categories).toEqual(['North', 'South']);
    expect(m.missingData).toBeFalsy();
    // Without a resolver the gap is reported instead of silently drawing an empty chart.
    expect(parseChart(xml).missingData).toBe(true);
  });

  it('prefers the cached values when present', () => {
    const xml = CHART('<c:ser><c:val><c:numRef><c:f>Summary!$B$5:$B$6</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>');
    const m = parseChart(xml, DEFAULT_THEME, () => ({ nums: [99, 99], strs: [] }));
    expect(m.plots[0].series[0].values).toEqual([1, 2]);
  });

  it('carries PowerPoint built-in table styles that python-pptx references only by GUID', () => {
    const st = builtinTableStyle('{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}')!;
    expect(st).toBeDefined();
    const first = st.children.find((c) => typeof c !== 'string' && c.local === 'firstRow');
    expect(JSON.stringify(first)).toContain('"val":"lt1"');   // white header text
    expect(JSON.stringify(first)).toContain('"val":"accent1"');
    expect(builtinTableStyle('{00000000-0000-0000-0000-000000000000}')).toBeUndefined();
  });

  it('finds contextualSpacing paragraph styles through basedOn chains', () => {
    const xml = '<w:styles><w:style w:type="paragraph" w:styleId="Normal"><w:pPr/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:basedOn w:val="Normal"/><w:pPr><w:contextualSpacing/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="MyList"><w:basedOn w:val="ListParagraph"/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="ListParagraph"/><w:pPr><w:contextualSpacing w:val="0"/></w:pPr></w:style>'
      + '<w:style w:type="character" w:styleId="Char"><w:pPr><w:contextualSpacing/></w:pPr></w:style></w:styles>';
    expect([...contextualStyles(xml)].sort()).toEqual(['listparagraph', 'mylist']);
  });

  it('draws blockArc as a band and smileyFace as a face', () => {
    const arc = presetGeometry('blockArc', 100, 100)!;
    expect(arc).toHaveLength(1);
    expect((arc[0].d.match(/A/g) ?? []).length).toBe(2);   // outer + inner arc
    expect(arc[0].d).toContain('L');
    const face = presetGeometry('smileyFace', 100, 100)!;
    expect(face.map((p) => p.fill)).toEqual(['norm', 'darken', 'none']);
  });
});
