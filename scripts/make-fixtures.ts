// Generates the test-document corpus in fixtures/ — deterministic, license-clean, and designed
// to exercise each renderer's features (styles, tables, merges, charts, images, lists, links,
// notes, transitions/animations, pagination, encodings, large-file virtualisation).
//
//   npm run fixtures
//
// Third-party producers are used where possible so files are "real world" (docx → docx library,
// pptx → PptxGenJS, pdf → pdf-lib, xls/ods → SheetJS); formats without a JS writer are authored
// directly from the specs (XLSX with full styling, ODT, ODP, EPUB, RTF, binary DOC/PPT).
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync, strToU8, zlibSync } from 'fflate';
import * as XLSX from '@e965/xlsx';
import { PDFDocument, StandardFonts, rgb, PDFName, PDFString } from 'pdf-lib';
import * as D from 'docx';
import PptxGenJS from 'pptxgenjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const OUT = join(ROOT, 'fixtures');
mkdirSync(OUT, { recursive: true });
const write = (name: string, data: Uint8Array | string) => { writeFileSync(join(OUT, name), data); console.log(`  ✓ ${name} (${(typeof data === 'string' ? Buffer.byteLength(data) : data.byteLength).toLocaleString()} B)`); };

// ---- tiny PNG encoder ------------------------------------------------------------------------
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = (b: Uint8Array) => { let c = 0xffffffff; for (const x of b) c = CRC[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
export function png(w: number, h: number, px: (x: number, y: number) => [number, number, number]): Uint8Array {
  const raw = new Uint8Array((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) { raw[y * (w * 3 + 1)] = 0; for (let x = 0; x < w; x++) { const [r, g, b] = px(x, y); const o = y * (w * 3 + 1) + 1 + x * 3; raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; } }
  const chunk = (type: string, data: Uint8Array) => { const out = new Uint8Array(12 + data.length); const v = new DataView(out.buffer); v.setUint32(0, data.length); out.set(strToU8(type), 4); out.set(data, 8); v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length))); return out; };
  const ihdr = new Uint8Array(13); const iv = new DataView(ihdr.buffer); iv.setUint32(0, w); iv.setUint32(4, h); ihdr[8] = 8; ihdr[9] = 2;
  const parts = [new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', zlibSync(raw)), chunk('IEND', new Uint8Array())];
  const out = new Uint8Array(parts.reduce((a, p) => a + p.length, 0)); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; } return out;
}
const sunset = png(320, 200, (x, y) => [Math.round(255 - y * 0.6), Math.round(120 + x * 0.3), Math.round(80 + y * 0.8)]);
const logo = png(96, 96, (x, y) => { const d = Math.hypot(x - 48, y - 48); return d < 40 ? (d < 24 ? [255, 196, 0] : [36, 99, 235]) : [255, 255, 255]; });

const zip = (files: Record<string, string | Uint8Array>, storeFirst?: string) => {
  const entries: Record<string, [Uint8Array, { level: 0 | 6 }]> = {};
  if (storeFirst) entries[storeFirst] = [typeof files[storeFirst] === 'string' ? strToU8(files[storeFirst] as string) : (files[storeFirst] as Uint8Array), { level: 0 }];
  for (const [k, v] of Object.entries(files)) if (k !== storeFirst) entries[k] = [typeof v === 'string' ? strToU8(v) : v, { level: 6 }];
  return zipSync(entries as never);
};
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// =============================================================================================
console.log('Generating fixtures →', OUT);

// ---- PDF (pdf-lib) ----------------------------------------------------------------------------
{
  const pdf = await PDFDocument.create();
  pdf.setTitle('docrender PDF fixture'); pdf.setAuthor('docrender'); pdf.setSubject('Rendering test');
  const helv = await pdf.embedFont(StandardFonts.Helvetica), bold = await pdf.embedFont(StandardFonts.HelveticaBold), times = await pdf.embedFont(StandardFonts.TimesRoman);
  const img = await pdf.embedPng(sunset);
  const p1 = pdf.addPage([595.28, 841.89]); // A4
  p1.drawText('Quarterly Report', { x: 56, y: 770, size: 28, font: bold, color: rgb(0.1, 0.2, 0.45) });
  p1.drawText('Revenue grew 18% year over year, driven by enterprise subscriptions.', { x: 56, y: 735, size: 12, font: helv });
  p1.drawRectangle({ x: 56, y: 520, width: 483, height: 190, color: rgb(0.93, 0.95, 0.99), borderColor: rgb(0.14, 0.39, 0.92), borderWidth: 1.5 });
  const bars = [120, 160, 140, 190];
  bars.forEach((h, i) => { p1.drawRectangle({ x: 90 + i * 110, y: 540, width: 60, height: h * 0.8, color: rgb(0.14, 0.39, 0.92 - i * 0.12) }); p1.drawText(`Q${i + 1}`, { x: 110 + i * 110, y: 526, size: 10, font: helv }); });
  p1.drawImage(img, { x: 56, y: 300, width: 240, height: 150 });
  p1.drawText('Figure 1 — Generated gradient image', { x: 56, y: 285, size: 9, font: times, color: rgb(0.35, 0.35, 0.35) });
  p1.drawText('Visit the documentation', { x: 320, y: 380, size: 12, font: helv, color: rgb(0.02, 0.39, 0.76) });
  const link = pdf.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [318, 375, 460, 393], Border: [0, 0, 0], A: { Type: 'Action', S: 'URI', URI: PDFString.of('https://example.org/docs') } });
  p1.node.set(PDFName.of('Annots'), pdf.context.obj([pdf.context.register(link)]));
  for (let i = 2; i <= 5; i++) {
    const landscape = i === 3;
    const p = pdf.addPage(landscape ? [792, 612] : [612, 792]);
    p.drawText(`Section ${i - 1}${landscape ? ' (landscape Letter)' : ''}`, { x: 56, y: p.getHeight() - 72, size: 22, font: bold });
    for (let l = 0; l < 28; l++) p.drawText(`Line ${l + 1}: The searchable needle phrase appears on page ${i}. Lorem ipsum dolor sit amet, consectetur.`, { x: 56, y: p.getHeight() - 110 - l * 18, size: 10.5, font: l % 7 === 0 ? times : helv });
  }
  write('sample.pdf', await pdf.save());
  // Large PDF for virtualisation
  const big = await PDFDocument.create();
  const f = await big.embedFont(StandardFonts.Helvetica);
  for (let i = 1; i <= 300; i++) { const p = big.addPage([612, 792]); p.drawText(`Page ${i} of 300`, { x: 56, y: 720, size: 24, font: f }); p.drawRectangle({ x: 56, y: 400, width: 500, height: 200, color: rgb((i % 10) / 10, 0.5, 1 - (i % 10) / 10) }); }
  write('large-300-pages.pdf', await big.save());
}

// ---- DOCX (docx library) + injected chart --------------------------------------------------
{
  const doc = new D.Document({
    creator: 'docrender', title: 'docrender DOCX fixture',
    styles: { paragraphStyles: [{ id: 'Callout', name: 'Callout', basedOn: 'Normal', run: { color: '1F4E79', italics: true, size: 26 }, paragraph: { spacing: { before: 120, after: 120 }, indent: { left: 720 } } }] },
    numbering: { config: [{ reference: 'steps', levels: [{ level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.START, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
    footnotes: { 1: { children: [new D.Paragraph('Source: internal finance dashboard, unaudited.')] } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 } } },
      headers: { default: new D.Header({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [new D.TextRun({ text: 'docrender · confidential', color: '808080', size: 18 })] })] }) },
      footers: { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.TextRun({ children: ['Page ', D.PageNumber.CURRENT, ' of ', D.PageNumber.TOTAL_PAGES], size: 18 })] })] }) },
      children: [
        new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: [new D.TextRun('Annual Planning Memo')] }),
        new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun('1. Summary')] }),
        new D.Paragraph({ children: [new D.TextRun('This document exercises '), new D.TextRun({ text: 'bold', bold: true }), new D.TextRun(', '), new D.TextRun({ text: 'italic', italics: true }), new D.TextRun(', '), new D.TextRun({ text: 'underlined', underline: {} }), new D.TextRun(', '), new D.TextRun({ text: 'coloured', color: 'C00000' }), new D.TextRun(', '), new D.TextRun({ text: 'highlighted', highlight: 'yellow' }), new D.TextRun(' and '), new D.TextRun({ text: 'superscript', superScript: true }), new D.TextRun(' text, with a footnote.'), new D.FootnoteReferenceRun(1)] }),
        new D.Paragraph({ style: 'Callout', children: [new D.TextRun('A custom paragraph style with indentation and spacing.')] }),
        new D.Paragraph({ children: [new D.ExternalHyperlink({ link: 'https://example.org', children: [new D.TextRun({ text: 'An external hyperlink', style: 'Hyperlink' })] })] }),
        new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun('2. Steps')] }),
        ...['Collect requirements', 'Benchmark renderers', 'Ship incrementally'].map((t) => new D.Paragraph({ numbering: { reference: 'steps', level: 0 }, children: [new D.TextRun(t)] })),
        ...['Bullet one', 'Bullet two'].map((t) => new D.Paragraph({ bullet: { level: 0 }, children: [new D.TextRun(t)] })),
        new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun('3. Budget table')] }),
        new D.Table({
          width: { size: 100, type: D.WidthType.PERCENTAGE },
          rows: [
            new D.TableRow({ tableHeader: true, children: ['Team', 'Q1', 'Q2', 'Total'].map((t) => new D.TableCell({ shading: { type: D.ShadingType.SOLID, color: '1F4E79', fill: '1F4E79' }, children: [new D.Paragraph({ children: [new D.TextRun({ text: t, bold: true, color: 'FFFFFF' })] })] })) }),
            new D.TableRow({ children: [new D.TableCell({ rowSpan: 2, children: [new D.Paragraph('Platform')] }), ...['120', '135', '255'].map((t) => new D.TableCell({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [new D.TextRun(t)] })] }))] }),
            new D.TableRow({ children: ['80', '95', '175'].map((t) => new D.TableCell({ shading: { type: D.ShadingType.SOLID, color: 'DEEAF6', fill: 'DEEAF6' }, children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [new D.TextRun(t)] })] })) }),
            new D.TableRow({ children: [new D.TableCell({ columnSpan: 3, children: [new D.Paragraph({ children: [new D.TextRun({ text: 'Grand total', bold: true })] })] }), new D.TableCell({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [new D.TextRun({ text: '430', bold: true })] })] })] }),
          ],
        }),
        new D.Paragraph({ children: [new D.ImageRun({ type: 'png', data: sunset, transformation: { width: 320, height: 200 }, altText: { title: 'Sunset', description: 'Gradient', name: 'sunset' } })] }),
        new D.Paragraph({ children: [new D.TextRun('CHART_PLACEHOLDER')] }),
        new D.Paragraph({ children: [new D.PageBreak()] }),
        new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, children: [new D.TextRun('4. Appendix')] }),
        ...Array.from({ length: 30 }, (_, i) => new D.Paragraph(`Appendix paragraph ${i + 1}: the searchable needle phrase is here.`)),
      ],
    }],
  });
  const buf = new Uint8Array(await D.Packer.toBuffer(doc));
  // Inject a native chart part where the placeholder paragraph is.
  const { unzipSync, strFromU8 } = await import('fflate');
  const files = unzipSync(buf);
  const docXml = strFromU8(files['word/document.xml']);
  const chartDrawing = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="501" name="Chart 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdChart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  files['word/document.xml'] = strToU8(docXml.replace(/<w:r>(?:(?!<w:r>).)*?CHART_PLACEHOLDER.*?<\/w:r>/s, chartDrawing));
  files['word/charts/chart1.xml'] = strToU8(chartXml('Budget by quarter', 'bar', ['Q1', 'Q2', 'Q3', 'Q4'], [['Platform', [120, 135, 150, 170]], ['Apps', [80, 95, 90, 120]]]));
  files['word/_rels/document.xml.rels'] = strToU8(strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>', '<Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>'));
  files['[Content_Types].xml'] = strToU8(strFromU8(files['[Content_Types].xml']).replace('</Types>', '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>'));
  write('sample.docx', zipSync(files));
}

function chartXml(title: string, kind: 'bar' | 'line' | 'pie', cats: string[], series: [string, number[]][]): string {
  const ser = series.map(([name, vals], i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>S!$${String.fromCharCode(66 + i)}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${esc(name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>${kind === 'pie' ? '' : ''}<c:cat><c:strRef><c:f>S!$A$2:$A$${cats.length + 1}</c:f><c:strCache><c:ptCount val="${cats.length}"/>${cats.map((c, k) => `<c:pt idx="${k}"><c:v>${esc(c)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>S!$B$2:$B$${cats.length + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`).join('');
  const plot = kind === 'bar' ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    : kind === 'line' ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    : `<c:pieChart><c:varyColors val="1"/>${ser}</c:pieChart>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${esc(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}</c:plotArea><c:legend><c:legendPos val="b"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

// ---- XLSX (hand-authored SpreadsheetML with full styling) ----------------------------------
{
  const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const strings: string[] = [];
  const S = (s: string) => { let i = strings.indexOf(s); if (i < 0) { strings.push(s); i = strings.length - 1; } return i; };
  // styles: 0 default, 1 header (bold white on navy, centred, border), 2 currency, 3 percent, 4 date, 5 wrap+top, 6 total (bold, top border double), 7 red negative format, 8 rotated 45, 9 italic grey
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet ${NS}>
<numFmts count="3"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/><numFmt numFmtId="166" formatCode="#,##0;[Red]-#,##0"/></numFmts>
<fonts count="4"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF1F4E79"/><name val="Calibri"/></font><font><i/><sz val="10"/><color rgb="FF7F7F7F"/><name val="Calibri"/></font></fonts>
<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border><border><left/><right/><top style="double"><color rgb="FF1F4E79"/></top><bottom style="medium"><color rgb="FF1F4E79"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="10"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/><xf numFmtId="10" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment wrapText="1" vertical="top"/></xf><xf numFmtId="164" fontId="2" fillId="0" borderId="2" xfId="0"/><xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment textRotation="45"/></xf><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>`;
  const c = (ref: string, v: string | number, s = 0, f?: string) => typeof v === 'number' ? `<c r="${ref}" s="${s}">${f ? `<f>${f}</f>` : ''}<v>${v}</v></c>` : `<c r="${ref}" s="${s}" t="s"><v>${S(v)}</v></c>`;
  const rows: string[] = [];
  rows.push(`<row r="1" ht="30" customHeight="1">${c('A1', 'Quarterly sales report — FY2026', 0).replace('s="0"', 's="9"')}</row>`);
  rows.push(`<row r="2">${['Region', 'Units', 'Revenue', 'Margin', 'Updated', 'Notes'].map((h, i) => c(`${String.fromCharCode(65 + i)}2`, h, 1)).join('')}</row>`);
  const data: [string, number, number, number, number, string][] = [
    ['North', 1200, 48250.5, 0.182, 46022, 'Strong enterprise demand'], ['South', 950, 31200, 0.141, 46023, 'Seasonal dip expected next quarter; inventory rebalanced across warehouses'],
    ['East', -40, -1800.25, -0.02, 46024, 'Returns exceeded sales'], ['West', 2100, 99120, 0.231, 46025, 'Record quarter'],
  ];
  data.forEach((d, i) => { const r = i + 3; rows.push(`<row r="${r}">${c(`A${r}`, d[0])}${c(`B${r}`, d[1], 7)}${c(`C${r}`, d[2], 2)}${c(`D${r}`, d[3], 3)}${c(`E${r}`, d[4], 4)}${c(`F${r}`, d[5], 5)}</row>`); });
  rows.push(`<row r="7">${c('A7', 'Total', 6)}${c('B7', 4210, 7, 'SUM(B3:B6)')}${c('C7', 176770.25, 6, 'SUM(C3:C6)')}</row>`);
  rows.push(`<row r="9">${c('A9', 'Merged & centred banner', 1)}</row>`);
  rows.push(`<row r="11">${c('A11', 'Rotated', 8)}<c r="B11" t="inlineStr"><is><r><t>Rich </t></r><r><rPr><b/><color rgb="FFC00000"/></rPr><t>inline</t></r><r><t xml:space="preserve"> text</t></r></is></c>${c('C11', 'This long text overflows into the empty cells to its right, as in Excel')}</row>`);
  rows.push(`<row r="12"><c r="A12" t="b"><v>1</v></c><c r="B12" t="e"><v>#DIV/0!</v></c>${c('C12', 'Link to docs')}${c('D12', 0.5, 0)}</row>`);
  const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetPr><tabColor rgb="FF1F4E79"/></sheetPr><dimension ref="A1:F12"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="5" width="12" customWidth="1"/><col min="6" max="6" width="28" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData><mergeCells count="2"><mergeCell ref="A1:F1"/><mergeCell ref="A9:F9"/></mergeCells><conditionalFormatting sqref="D3:D6"><cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>0</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B3:B6"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting><hyperlinks><hyperlink ref="C12" r:id="rIdLink"/></hyperlinks><drawing r:id="rIdDrw"/></worksheet>`;
  // Sheet 2: 50,000 rows for virtualisation + frozen first column
  const big: string[] = [];
  big.push(`<row r="1">${['ID', 'Name', 'Value', 'Category'].map((h, i) => c(`${String.fromCharCode(65 + i)}1`, h, 1)).join('')}</row>`);
  for (let r = 2; r <= 50001; r++) big.push(`<row r="${r}"><c r="A${r}"><v>${r - 1}</v></c><c r="B${r}" t="inlineStr"><is><t>Item ${r - 1}</t></is></c><c r="C${r}" s="2"><v>${((r * 7919) % 100000) / 100}</v></c><c r="D${r}" t="inlineStr"><is><t>${['alpha', 'beta', 'gamma', 'delta'][r % 4]}</t></is></c></row>`);
  const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="16" customWidth="1"/><col min="3" max="3" width="12" customWidth="1"/></cols><sheetData>${big.join('')}</sheetData></worksheet>`;
  const sst = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst ${NS} count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`;
  const drawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
<xdr:twoCellAnchor><xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="914400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Logo" descr="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
  const theme = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
  const rel = (id: string, type: string, target: string, ext = false) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`;
  const rels = (...r: string[]) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r.join('')}</Relationships>`;
  write('sample.xlsx', zip({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`,
    '_rels/.rels': rels(rel('rId1', 'officeDocument', 'xl/workbook.xml')),
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${NS}><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Summary" sheetId="1" r:id="rId1"/><sheet name="Data (50k rows)" sheetId="2" r:id="rId2"/><sheet name="Hidden" sheetId="3" state="hidden" r:id="rId2"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels(rel('rId1', 'worksheet', 'worksheets/sheet1.xml'), rel('rId2', 'worksheet', 'worksheets/sheet2.xml'), rel('rId3', 'styles', 'styles.xml'), rel('rId4', 'sharedStrings', 'sharedStrings.xml'), rel('rId5', 'theme', 'theme/theme1.xml')),
    'xl/worksheets/sheet1.xml': sheet1, 'xl/worksheets/sheet2.xml': sheet2,
    'xl/worksheets/_rels/sheet1.xml.rels': rels(rel('rIdDrw', 'drawing', '../drawings/drawing1.xml'), rel('rIdLink', 'hyperlink', 'https://example.org/sales', true)),
    'xl/drawings/drawing1.xml': drawing,
    'xl/drawings/_rels/drawing1.xml.rels': rels(rel('rIdChart', 'chart', '../charts/chart1.xml'), rel('rIdImg', 'image', '../media/logo.png')),
    'xl/charts/chart1.xml': chartXml('Revenue by region', 'bar', ['North', 'South', 'East', 'West'], [['Revenue', [48250, 31200, -1800, 99120]]]),
    'xl/media/logo.png': logo, 'xl/styles.xml': styles, 'xl/sharedStrings.xml': sst, 'xl/theme/theme1.xml': theme,
  }));
}

// ---- XLS / ODS (SheetJS writers) --------------------------------------------------------------
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([['Product', 'Price', 'Qty', 'Total'], ['Widget', 4.5, 10, { f: 'B2*C2', v: 45 }], ['Gadget', 12.25, 3, { f: 'B3*C3', v: 36.75 }], ['Doohickey', 0.99, 120, { f: 'B4*C4', v: 118.8 }], ['Merged note across columns'], ['Date', { t: 'n', v: 46022, z: 'yyyy-mm-dd' }]]);
  ws['!merges'] = [{ s: { r: 4, c: 0 }, e: { r: 4, c: 3 } }];
  ws['!cols'] = [{ wch: 18 }, { wch: 10 }, { wch: 8 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, ws, 'Inventory');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(Array.from({ length: 500 }, (_, i) => [i + 1, `Row ${i + 1}`, Math.round(Math.sin(i) * 1000) / 10])), 'Series');
  write('sample.xls', new Uint8Array(XLSX.write(wb, { bookType: 'biff8', type: 'array' })));
  write('sample.ods', new Uint8Array(XLSX.write(wb, { bookType: 'ods', type: 'array' })));
}

// ---- PPTX (PptxGenJS) + injected transition & build animations ------------------------------
{
  const p = new PptxGenJS();
  p.layout = 'LAYOUT_WIDE';
  p.title = 'docrender PPTX fixture';
  p.defineSlideMaster({ title: 'BRAND', background: { color: 'FFFFFF' }, objects: [{ rect: { x: 0, y: 7.0, w: '100%', h: 0.5, fill: { color: '1F4E79' } } }, { text: { text: 'docrender', options: { x: 0.4, y: 7.05, w: 4, h: 0.4, color: 'FFFFFF', fontSize: 12 } } }], slideNumber: { x: 12.4, y: 7.05, color: 'FFFFFF', fontSize: 12 } });
  const s1 = p.addSlide({ masterName: 'BRAND' });
  s1.background = { color: '0B1F3A' };
  s1.addText('Universal Document Rendering', { x: 0.8, y: 2.2, w: 11.7, h: 1.4, fontSize: 44, bold: true, color: 'FFFFFF', fontFace: 'Calibri' });
  s1.addText('Native fidelity across 20+ formats', { x: 0.8, y: 3.6, w: 11.7, h: 0.8, fontSize: 24, color: 'F5A524' });
  s1.addNotes('Speaker notes: welcome everyone and introduce the project.');
  const s2 = p.addSlide({ masterName: 'BRAND' });
  s2.addText('Why native rendering?', { x: 0.6, y: 0.4, w: 12, h: 0.9, fontSize: 32, bold: true, color: '1F4E79' });
  s2.addText([{ text: 'Preserves layout and typography', options: { bullet: true } }, { text: 'Selectable, searchable text', options: { bullet: true } }, { text: 'No lossy PDF or image conversion', options: { bullet: { indent: 20 }, indentLevel: 1 } }, { text: 'Works offline in the browser', options: { bullet: { type: 'number' } } }], { x: 0.8, y: 1.5, w: 6.5, h: 4, fontSize: 20, color: '222222' });
  s2.addShape(p.ShapeType.roundRect, { x: 8, y: 1.6, w: 4.4, h: 1.4, fill: { color: '2463EB' }, rectRadius: 0.2, line: { color: '1F4E79', width: 2 } });
  s2.addText('Rounded rectangle', { x: 8, y: 1.6, w: 4.4, h: 1.4, align: 'center', valign: 'middle', color: 'FFFFFF', fontSize: 18 });
  s2.addShape(p.ShapeType.ellipse, { x: 8.2, y: 3.4, w: 1.6, h: 1.6, fill: { color: 'F5A524' } });
  s2.addShape(p.ShapeType.rightArrow, { x: 10.1, y: 3.7, w: 2.2, h: 1.0, fill: { color: '70AD47' }, rotate: 0 });
  s2.addShape(p.ShapeType.star5, { x: 8.4, y: 5.2, w: 1.2, h: 1.2, fill: { color: 'C00000' } });
  s2.addShape(p.ShapeType.line, { x: 10, y: 5.6, w: 2.4, h: 0, line: { color: '444444', width: 3, dashType: 'dash', endArrowType: 'triangle' } });
  s2.addNotes('Explain each benefit; the bullets build in on click.');
  const s3 = p.addSlide({ masterName: 'BRAND' });
  s3.addText('Budget by quarter', { x: 0.6, y: 0.4, w: 12, h: 0.9, fontSize: 32, bold: true, color: '1F4E79' });
  s3.addChart(p.ChartType.bar, [{ name: 'Platform', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [120, 135, 150, 170] }, { name: 'Apps', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [80, 95, 90, 120] }], { x: 0.6, y: 1.4, w: 7, h: 5.2, showLegend: true, legendPos: 'b' });
  s3.addChart(p.ChartType.pie, [{ name: 'Share', labels: ['North', 'South', 'East', 'West'], values: [27, 18, 5, 50] }], { x: 7.8, y: 1.4, w: 5, h: 5.2, showLegend: true, legendPos: 'r', showPercent: true });
  const s4 = p.addSlide({ masterName: 'BRAND' });
  s4.addText('Table and image', { x: 0.6, y: 0.4, w: 12, h: 0.9, fontSize: 32, bold: true, color: '1F4E79' });
  s4.addTable([[{ text: 'Format', options: { bold: true, color: 'FFFFFF', fill: { color: '1F4E79' } } }, { text: 'Engine', options: { bold: true, color: 'FFFFFF', fill: { color: '1F4E79' } } }, { text: 'Fidelity', options: { bold: true, color: 'FFFFFF', fill: { color: '1F4E79' } } }], ['PDF', 'PDF.js', 'native'], ['DOCX', 'docx-preview', 'high'], ['PPTX', 'docrender', 'high'], [{ text: 'Merged footer row', options: { colspan: 3, italic: true } }]] as never, { x: 0.6, y: 1.5, w: 7.2, colW: [2.2, 2.8, 2.2], fontSize: 16, border: { type: 'solid', color: 'BFBFBF', pt: 1 } });
  s4.addImage({ data: `data:image/png;base64,${Buffer.from(sunset).toString('base64')}`, x: 8.3, y: 1.5, w: 4.2, h: 2.6 });
  s4.addImage({ data: `data:image/png;base64,${Buffer.from(logo).toString('base64')}`, x: 9.4, y: 4.4, w: 2, h: 2, rounding: true });
  s4.addText('Searchable needle phrase on the last slide', { x: 0.6, y: 6.2, w: 8, h: 0.5, fontSize: 14, italic: true, color: '7F7F7F' });
  const buf = new Uint8Array(await p.write({ outputType: 'uint8array' }) as Uint8Array);
  const { unzipSync, strFromU8 } = await import('fflate');
  const files = unzipSync(buf);
  // Inject: fade transition on slide 2 + click-build (fade) of the bullet paragraphs; push on slide 3.
  const s2x = strFromU8(files['ppt/slides/slide2.xml']);
  const bodyId = s2x.match(/<p:cNvPr id="(\d+)" name="Text 1"/)?.[1] ?? s2x.match(/<p:sp>.*?<p:cNvPr id="(\d+)"/s)?.[1] ?? '3';
  const timing = `<p:transition spd="med"><p:fade/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${[0, 1, 2, 3].map((k) => `<p:par><p:cTn id="${10 + k * 4}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${11 + k * 4}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${12 + k * 4}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${13 + k * 4}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${bodyId}"><p:txEl><p:pRg st="${k}" end="${k}"/></p:txEl></p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${100 + k}" dur="500"/><p:tgtEl><p:spTgt spid="${bodyId}"><p:txEl><p:pRg st="${k}" end="${k}"/></p:txEl></p:spTgt></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`).join('')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  files['ppt/slides/slide2.xml'] = strToU8(s2x.replace(/<p:clrMapOvr>[\s\S]*?<\/p:clrMapOvr>/, (m) => m + timing));
  const s3x = strFromU8(files['ppt/slides/slide3.xml']);
  files['ppt/slides/slide3.xml'] = strToU8(s3x.replace(/<p:clrMapOvr>[\s\S]*?<\/p:clrMapOvr>/, (m) => `${m}<p:transition spd="slow"><p:push dir="u"/></p:transition>`));
  write('sample.pptx', zipSync(files));
}

// ---- ODT -------------------------------------------------------------------------------------
const ODF_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"';
const manifest = (mime: string, extra: string[] = []) => `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mime}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>${extra.map((e) => `<manifest:file-entry manifest:full-path="${e}" manifest:media-type="image/png"/>`).join('')}</manifest:manifest>`;
const odfMeta = (title: string) => `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${ODF_NS} office:version="1.3"><office:meta><dc:title>${title}</dc:title><dc:creator>docrender</dc:creator><meta:generator>docrender fixtures</meta:generator></office:meta></office:document-meta>`;
{
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ODF_NS} office:version="1.3"><office:font-face-decls><style:font-face style:name="Liberation Serif" svg:font-family="'Liberation Serif'"/><style:font-face style:name="Liberation Sans" svg:font-family="'Liberation Sans'"/></office:font-face-decls><office:styles><style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.1in"/><style:text-properties style:font-name="Liberation Serif" fo:font-size="12pt"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/><style:style style:name="Heading_1" style:display-name="Heading 1" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-top="0.25in" fo:margin-bottom="0.1in"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:font-weight="bold" fo:color="#1f4e79"/></style:style><style:style style:name="Quote" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.5in" fo:border-left="3pt solid #2463eb" fo:padding-left="0.1in"/><style:text-properties fo:font-style="italic" fo:color="#444444"/></style:style><text:list-style style:name="Bullets"><text:list-level-style-bullet text:level="1" text:bullet-char="•"/></text:list-style><text:list-style style:name="Numbers"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="8.5in" fo:page-height="11in" fo:margin-top="0.79in" fo:margin-bottom="0.79in" fo:margin-left="0.79in" fo:margin-right="0.79in"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"><style:header><text:p text:style-name="Standard">ODT header — docrender</text:p></style:header></style:master-page></office:master-styles></office:document-styles>`;
  const para = (t: string, s = 'Standard') => `<text:p text:style-name="${s}">${t}</text:p>`;
  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODF_NS} office:version="1.3"><office:automatic-styles><style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#c00000"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties style:text-underline-style="solid" fo:background-color="#ffff00"/></style:style><style:style style:name="Tbl" style:family="table"><style:table-properties style:width="6.5in"/></style:style><style:style style:name="TblCell" style:family="table-cell"><style:table-cell-properties fo:border="0.5pt solid #000000" fo:padding="0.04in"/></style:style><style:style style:name="TblHead" style:family="table-cell"><style:table-cell-properties fo:background-color="#1f4e79" fo:border="0.5pt solid #000000" fo:padding="0.04in"/></style:style><style:style style:name="PHead" style:family="paragraph"><style:text-properties fo:color="#ffffff" fo:font-weight="bold"/></style:style><style:style style:name="PCenter" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center"/></style:style><style:style style:name="PBreak" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-before="page"/></style:style><style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:wrap="none"/></style:style></office:automatic-styles><office:body><office:text>
<text:h text:style-name="Heading_1" text:outline-level="1">OpenDocument Text fixture</text:h>
${para('Paragraph with <text:span text:style-name="T1">bold red</text:span> and <text:span text:style-name="T2">underlined highlighted</text:span> runs, two<text:s text:c="3"/>extra spaces, a<text:tab/>tab and a <text:a xlink:type="simple" xlink:href="https://example.org">hyperlink</text:a>.<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>A footnote in ODF.</text:p></text:note-body></text:note>')}
${para('An indented quotation styled with a left border.', 'Quote')}
<text:list text:style-name="Bullets"><text:list-item>${para('First bullet')}</text:list-item><text:list-item>${para('Second bullet')}</text:list-item></text:list>
<text:list text:style-name="Numbers"><text:list-item>${para('Step one')}</text:list-item><text:list-item>${para('Step two')}</text:list-item></text:list>
<table:table table:name="Budget" table:style-name="Tbl"><table:table-column table:number-columns-repeated="3"/><table:table-row>${['Team', 'Q1', 'Q2'].map((t) => `<table:table-cell table:style-name="TblHead">${para(t, 'PHead')}</table:table-cell>`).join('')}</table:table-row><table:table-row><table:table-cell table:style-name="TblCell">${para('Platform')}</table:table-cell><table:table-cell table:style-name="TblCell">${para('120')}</table:table-cell><table:table-cell table:style-name="TblCell">${para('135')}</table:table-cell></table:table-row><table:table-row><table:table-cell table:style-name="TblCell" table:number-columns-spanned="2">${para('Merged cell spanning two columns')}</table:table-cell><table:covered-table-cell/><table:table-cell table:style-name="TblCell">${para('255')}</table:table-cell></table:table-row></table:table>
<text:p text:style-name="PCenter"><draw:frame draw:style-name="fr1" draw:name="Image1" text:anchor-type="as-char" svg:width="3.33in" svg:height="2.08in"><draw:image xlink:href="Pictures/sunset.png" xlink:type="simple"/></draw:frame></text:p>
<text:p text:style-name="PBreak">Second page after an explicit page break. The searchable needle phrase is here.</text:p>
${Array.from({ length: 8 }, (_, i) => para(`Filler paragraph ${i + 1}.`)).join('')}
<text:soft-page-break/>${para('Third page, after a soft page break written by the producer.')}
</office:text></office:body></office:document-content>`;
  write('sample.odt', zip({ mimetype: 'application/vnd.oasis.opendocument.text', 'content.xml': content, 'styles.xml': styles, 'meta.xml': odfMeta('ODT fixture'), 'Pictures/sunset.png': sunset, 'META-INF/manifest.xml': manifest('application/vnd.oasis.opendocument.text', ['Pictures/sunset.png']) }, 'mimetype'));
}

// ---- ODP -------------------------------------------------------------------------------------
{
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ODF_NS} office:version="1.3"><office:styles><style:style style:name="Title" style:family="presentation"><style:graphic-properties draw:fill="none" draw:stroke="none"/><style:text-properties fo:font-size="36pt" fo:font-weight="bold" fo:color="#1f4e79"/></style:style></office:styles><office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="28cm" fo:page-height="15.75cm"/></style:page-layout><style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#f4f7fb"/></style:style></office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1" draw:style-name="dp1"><draw:custom-shape draw:style-name="band" svg:x="0cm" svg:y="14.75cm" svg:width="28cm" svg:height="1cm"><draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape></style:master-page></office:master-styles></office:document-styles>`;
  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODF_NS} office:version="1.3"><office:automatic-styles><style:style style:name="band" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#1f4e79" draw:stroke="none"/></style:style><style:style style:name="blue" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#2463eb" svg:stroke-color="#1f4e79" svg:stroke-width="0.05cm" draw:textarea-vertical-align="middle"/></style:style><style:style style:name="amber" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#f5a524" draw:stroke="none"/></style:style><style:style style:name="noframe" style:family="graphic"><style:graphic-properties draw:fill="none" draw:stroke="none"/></style:style><style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#ffffff" fo:font-size="20pt"/></style:style><style:style style:name="P2" style:family="paragraph"><style:text-properties fo:font-size="22pt"/></style:style></office:automatic-styles><office:body><office:presentation>
<draw:page draw:name="Title" draw:master-page-name="Default"><draw:frame presentation:class="title" presentation:style-name="Title" draw:style-name="noframe" svg:x="2cm" svg:y="5cm" svg:width="24cm" svg:height="3cm"><draw:text-box><text:p>OpenDocument Presentation</text:p></draw:text-box></draw:frame><draw:frame draw:style-name="noframe" svg:x="2cm" svg:y="8.5cm" svg:width="24cm" svg:height="2cm"><draw:text-box><text:p text:style-name="P2">Rendered natively by docrender</text:p></draw:text-box></draw:frame></draw:page>
<draw:page draw:name="Shapes" draw:master-page-name="Default"><draw:frame presentation:class="title" presentation:style-name="Title" draw:style-name="noframe" svg:x="1.5cm" svg:y="0.8cm" svg:width="25cm" svg:height="2cm"><draw:text-box><text:p>Shapes and text</text:p></draw:text-box></draw:frame><draw:custom-shape draw:style-name="blue" svg:x="2cm" svg:y="4cm" svg:width="8cm" svg:height="4cm"><text:p text:style-name="P1">Rounded box</text:p><draw:enhanced-geometry draw:type="round-rectangle"/></draw:custom-shape><draw:custom-shape draw:style-name="amber" svg:x="12cm" svg:y="4cm" svg:width="4cm" svg:height="4cm"><draw:enhanced-geometry draw:type="ellipse"/></draw:custom-shape><draw:custom-shape draw:style-name="blue" svg:x="18cm" svg:y="4.5cm" svg:width="7cm" svg:height="3cm"><draw:enhanced-geometry draw:type="right-arrow"/></draw:custom-shape><draw:frame draw:style-name="noframe" svg:x="2cm" svg:y="9.5cm" svg:width="24cm" svg:height="3cm"><draw:text-box><text:list><text:list-item><text:p text:style-name="P2">Bullet item one</text:p></text:list-item><text:list-item><text:p text:style-name="P2">Searchable needle phrase</text:p></text:list-item></text:list></draw:text-box></draw:frame></draw:page>
<draw:page draw:name="Image" draw:master-page-name="Default"><draw:frame presentation:class="title" presentation:style-name="Title" draw:style-name="noframe" svg:x="1.5cm" svg:y="0.8cm" svg:width="25cm" svg:height="2cm"><draw:text-box><text:p>An embedded picture</text:p></draw:text-box></draw:frame><draw:frame svg:x="7cm" svg:y="3.5cm" svg:width="14cm" svg:height="8.75cm"><draw:image xlink:href="Pictures/sunset.png"/></draw:frame></draw:page>
</office:presentation></office:body></office:document-content>`;
  write('sample.odp', zip({ mimetype: 'application/vnd.oasis.opendocument.presentation', 'content.xml': content, 'styles.xml': styles, 'meta.xml': odfMeta('ODP fixture'), 'Pictures/sunset.png': sunset, 'META-INF/manifest.xml': manifest('application/vnd.oasis.opendocument.presentation', ['Pictures/sunset.png']) }, 'mimetype'));
}

// ---- RTF -------------------------------------------------------------------------------------
{
  const hex = Buffer.from(logo).toString('hex').replace(/(.{128})/g, '$1\n');
  const rtf = String.raw`{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\froman\fcharset0 Times New Roman;}{\f1\fswiss\fcharset0 Arial;}{\f2\fmodern\fcharset0 Courier New;}}
{\colortbl;\red31\green78\blue121;\red192\green0\blue0;\red255\green255\blue0;\red222\green234\blue246;}
{\info{\title RTF fixture}{\author docrender}}
\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440
\pard\qc\sb240\sa240\f1\fs40\b\cf1 Rich Text Format fixture\b0\cf0\par
\pard\sa120\f0\fs24 Plain, {\b bold}, {\i italic}, {\ul underline}, {\strike strike}, {\cf2 red}, {\highlight3 highlighted}, x{\super 2} and H{\sub 2}O. Unicode: \U8364?uro, caf\'e9, \U26085?\U26412? and an em dash \emdash  here.\par
\pard\li720\ri720\sa120\qj {\i An indented, justified paragraph that is long enough to wrap across several lines so that the justification and the left and right indents are visible in the rendering.}\par
\pard\sa120 {\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt {\ul\cf1 A hyperlink field}}} after the link.\par
\pard\sa60{\pntext\'95\tab}First bullet\par
{\pntext\'95\tab}Second bullet\par
\pard\sa120\par
\trowd\trgaph108\clcbpat1\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx3000\clcbpat1\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx6000\clcbpat1\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx9000
\pard\intbl{\b\cf0 Team}\cell{\b Q1}\cell{\b Q2}\cell\row
\trowd\trgaph108\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx3000\clcbpat4\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx6000\clbrdrt\brdrs\clbrdrb\brdrs\clbrdrl\brdrs\clbrdrr\brdrs\cellx9000
\pard\intbl Platform\cell 120\cell 135\cell\row
\pard\sa120\par
\pard\qc{\pict\pngblip\picw96\pich96\picwgoal1440\pichgoal1440
${hex}}\par
\pard\sa120{\f2\fs20 Monospaced: const x = 42;}\par
\page
\pard\sa120 Second page after an explicit page break. The searchable needle phrase is here.\par
}`;
  // esbuild cooks \uXXXX inside String.raw, so RTF unicode escapes are authored as \UXXXX.
  write('sample.rtf', rtf.replace(/\\U(\d+)/g, '\\u$1'));
}

// ---- EPUB 3 (with NCX for EPUB 2 readers) ---------------------------------------------------
{
  const xhtml = (title: string, body: string) => `<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE html><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="en"><head><title>${title}</title><link rel="stylesheet" type="text/css" href="../css/book.css"/></head><body>${body}</body></html>`;
  write('sample.epub', zip({
    mimetype: 'application/epub+zip',
    'META-INF/container.xml': `<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>`,
    'OEBPS/content.opf': `<?xml version="1.0" encoding="UTF-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="uid">urn:uuid:12345678-1234-4234-8234-123456789abc</dc:identifier><dc:title>The docrender Sampler</dc:title><dc:creator>docrender</dc:creator><dc:language>en</dc:language><meta property="dcterms:modified">2026-01-01T00:00:00Z</meta></metadata><manifest><item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/><item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/><item id="css" href="css/book.css" media-type="text/css"/><item id="img" href="images/sunset.png" media-type="image/png"/><item id="c1" href="text/ch1.xhtml" media-type="application/xhtml+xml"/><item id="c2" href="text/ch2.xhtml" media-type="application/xhtml+xml"/><item id="c3" href="text/ch3.xhtml" media-type="application/xhtml+xml"/></manifest><spine toc="ncx"><itemref idref="c1"/><itemref idref="c2"/><itemref idref="c3"/></spine></package>`,
    'OEBPS/nav.xhtml': `<?xml version="1.0" encoding="UTF-8"?><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>Contents</title></head><body><nav epub:type="toc"><ol><li><a href="text/ch1.xhtml">Chapter 1 — Beginnings</a></li><li><a href="text/ch2.xhtml">Chapter 2 — Pictures</a><ol><li><a href="text/ch2.xhtml#figure">The figure</a></li></ol></li><li><a href="text/ch3.xhtml">Chapter 3 — Endings</a></li></ol></nav></body></html>`,
    'OEBPS/toc.ncx': `<?xml version="1.0" encoding="UTF-8"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><head><meta name="dtb:uid" content="urn:uuid:12345678-1234-4234-8234-123456789abc"/></head><docTitle><text>The docrender Sampler</text></docTitle><navMap><navPoint id="n1" playOrder="1"><navLabel><text>Chapter 1</text></navLabel><content src="text/ch1.xhtml"/></navPoint><navPoint id="n2" playOrder="2"><navLabel><text>Chapter 2</text></navLabel><content src="text/ch2.xhtml"/></navPoint><navPoint id="n3" playOrder="3"><navLabel><text>Chapter 3</text></navLabel><content src="text/ch3.xhtml"/></navPoint></navMap></ncx>`,
    'OEBPS/css/book.css': `body{font-family:Georgia,serif;color:#222}h1{font-family:"Helvetica Neue",Arial,sans-serif;color:#1f4e79;border-bottom:2px solid #f5a524;padding-bottom:.2em}p{text-indent:1.5em;margin:.4em 0}p.first{text-indent:0}p.first::first-letter{font-size:3em;float:left;line-height:.8;padding-right:.08em;color:#c00000}.figure{text-align:center}.figure img{max-width:80%;border-radius:8px}blockquote{font-style:italic;border-left:3px solid #ccc;padding-left:1em;margin-left:0}`,
    'OEBPS/images/sunset.png': sunset,
    'OEBPS/text/ch1.xhtml': xhtml('Chapter 1', `<h1>Chapter 1 — Beginnings</h1><p class="first">It was a bright cold day in the rendering lab, and the clocks were striking thirteen. ${'The publisher stylesheet controls the typography of this book. '.repeat(6)}</p><p>Continue to <a href="ch2.xhtml#figure">the figure in chapter 2</a>.</p><blockquote>A quotation, styled by the book's CSS.</blockquote>`),
    'OEBPS/text/ch2.xhtml': xhtml('Chapter 2', `<h1>Chapter 2 — Pictures</h1><p class="first">${'Images inside the book are resolved from the archive. '.repeat(10)}</p><div class="figure" id="figure"><img src="../images/sunset.png" alt="A sunset gradient"/><p>Figure 1. A generated sunset.</p></div>`),
    'OEBPS/text/ch3.xhtml': xhtml('Chapter 3', `<h1>Chapter 3 — Endings</h1><p class="first">The searchable needle phrase lives in the final chapter. ${'Every story ends. '.repeat(12)}</p>`),
  }, 'mimetype'));
}

// ---- legacy binary DOC / PPT (spec-authored streams in a real CFB container) ------------------
{
  // Word 97 FIB + piece table with one compressed (CP-1252) and one Unicode piece.
  const textA = 'Legacy Word Document\rThis .doc file was authored from the MS-DOC specification. Café prices: 5€? \x13 HYPERLINK "https://example.org" \x14Example link\x15 inside.\r';
  const textB = 'Unicode piece: Ünïcödé — ✓ 日本語\rCell A\x07Cell B\x07\x07Searchable needle phrase on page one.\r\fSecond page after a page break.\r';
  const wd = new Uint8Array(4096);
  const v = new DataView(wd.buffer);
  v.setUint16(0, 0xa5ec, true); v.setUint16(2, 0x00c1, true); v.setUint16(0x0a, 0x0200, true); // fWhichTblStm = 1Table
  let o = 32;
  v.setUint16(o, 14, true); o += 2 + 28; // csw + fibRgW
  v.setUint16(o, 22, true); const lw = o + 2; o += 2 + 88; // cslw + fibRgLw
  const total = textA.length + textB.length;
  v.setInt32(lw + 3 * 4, total, true); // ccpText
  v.setUint16(o, 93, true); const fcl = o + 2; // cbRgFcLcb, FibRgFcLcb97
  const posA = 1024, posB = 2048;
  for (let i = 0; i < textA.length; i++) wd[posA + i] = textA.charCodeAt(i) === 0x20ac ? 0x80 : textA.charCodeAt(i) & 0xff;
  for (let i = 0; i < textB.length; i++) v.setUint16(posB + i * 2, textB.charCodeAt(i), true);
  const table = new Uint8Array(256);
  const tv = new DataView(table.buffer);
  const plcLen = 3 * 4 + 2 * 8;
  table[0] = 0x02; tv.setUint32(1, plcLen, true);
  tv.setUint32(5, 0, true); tv.setUint32(9, textA.length, true); tv.setUint32(13, total, true);
  tv.setUint16(17, 0, true); tv.setUint32(19, (posA * 2) | 0x40000000, true); tv.setUint16(23, 0, true);
  tv.setUint16(25, 0, true); tv.setUint32(27, posB, true); tv.setUint16(31, 0, true);
  v.setUint32(fcl + 33 * 8, 0, true); v.setUint32(fcl + 33 * 8 + 4, 5 + plcLen, true);
  const cfb = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(cfb, '/WordDocument', wd);
  XLSX.CFB.utils.cfb_add(cfb, '/1Table', table);
  write('sample.doc', new Uint8Array(XLSX.CFB.write(cfb, { type: 'array' }) as ArrayBuffer));

  // PowerPoint 97: DocumentContainer → SlideListWithText(slides) + SlideListWithText(notes)
  const rec = (ver: number, inst: number, type: number, body: Uint8Array) => { const h = new Uint8Array(8 + body.length); const dv = new DataView(h.buffer); dv.setUint16(0, (inst << 4) | ver, true); dv.setUint16(2, type, true); dv.setUint32(4, body.length, true); h.set(body, 8); return h; };
  const cat = (...a: Uint8Array[]) => { const out = new Uint8Array(a.reduce((s, x) => s + x.length, 0)); let q = 0; for (const x of a) { out.set(x, q); q += x.length; } return out; };
  const u32 = (n: number) => { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, n, true); return b; };
  const chars = (s: string) => { const b = new Uint8Array(s.length * 2); const dv = new DataView(b.buffer); for (let i = 0; i < s.length; i++) dv.setUint16(i * 2, s.charCodeAt(i), true); return b; };
  const bytes = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0) & 0xff);
  const persist = (id: number) => rec(0, 0, 0x03f3, cat(u32(id), u32(0), u32(0), u32(id), u32(0)));
  const slide = (id: number, title: string, body: string) => cat(persist(id), rec(0, 0, 0x0f9f, u32(0)), rec(0, 0, 0x0fa0, chars(title)), rec(0, 0, 0x0f9f, u32(1)), rec(0, 0, 0x0fa8, bytes(body)));
  const slides = rec(0xf, 0, 0x0ff0, cat(slide(256, 'Legacy Presentation', 'Authored from the MS-PPT specification\rSecond bullet'), slide(257, 'Agenda', 'Introduction\rSearchable needle phrase\rQuestions'), slide(258, 'Thank you', 'Unicode body ✓')));
  const notes = rec(0xf, 2, 0x0ff0, cat(persist(512), rec(0, 0, 0x0f9f, u32(2)), rec(0, 0, 0x0fa0, chars('Notes for slide one'))));
  const docc = rec(0xf, 0, 0x03e8, cat(rec(0, 0, 0x03e9, new Uint8Array(40)), slides, notes));
  const pcfb = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(pcfb, '/PowerPoint Document', docc);
  XLSX.CFB.utils.cfb_add(pcfb, '/Current User', new Uint8Array(32));
  write('sample.ppt', new Uint8Array(XLSX.CFB.write(pcfb, { type: 'array' }) as ArrayBuffer));
}

// ---- text & data ---------------------------------------------------------------------------
write('sample.txt', `docrender plain-text fixture\n============================\n\nUTF-8 text: café, naïve, 日本語, emoji 🎉, Ελληνικά, עברית.\n\tTab-indented line.\nTrailing spaces preserved →   \n\nThe searchable needle phrase is on line 9.\n`);
write('large.log', Array.from({ length: 200000 }, (_, i) => `2026-01-01T00:${String(Math.floor(i / 60) % 60).padStart(2, '0')}:${String(i % 60).padStart(2, '0')}.${String(i % 1000).padStart(3, '0')}Z ${['INFO', 'DEBUG', 'WARN', 'ERROR'][i % 4]} worker-${i % 16} request ${i} handled in ${(i * 37) % 900}ms${i === 150000 ? ' needle-at-150000' : ''}`).join('\n'));
write('sample.md', `---\ntitle: Markdown fixture\ntags: [docs, test]\n---\n\n# Markdown fixture\n\nA paragraph with **bold**, *italic*, \`inline code\`, ~~strikethrough~~ and a [link](https://example.org).\n\n## Lists\n\n- Item one\n- Item two\n  - Nested item\n\n1. First\n2. Second\n\n- [x] Done task\n- [ ] Open task\n\n## Table\n\n| Format | Engine | Fidelity |\n|:--|:--|--:|\n| PDF | PDF.js | native |\n| DOCX | docx-preview | high |\n\n## Code\n\n\`\`\`ts\nconst doc = await renderDocument(el, file);\n\`\`\`\n\n> A blockquote with the searchable needle phrase.\n\n<script>alert('xss')</script>\n<img src=x onerror="alert('xss')">\n`);
write('sample.json', JSON.stringify({ name: 'docrender', version: '0.1.0', formats: ['pdf', 'docx', 'xlsx', 'pptx'], nested: { deep: { deeper: { value: 42, flag: true, nothing: null } } }, list: Array.from({ length: 25 }, (_, i) => ({ id: i, label: `item ${i}`, needle: i === 17 ? 'searchable needle phrase' : undefined })), url: 'https://example.org' }, null, 2));
write('large.json', JSON.stringify({ rows: Array.from({ length: 100000 }, (_, i) => ({ id: i, name: `row-${i}`, score: (i * 7919) % 1000, tags: ['a', 'b'] })) }));
write('sample.xml', `<?xml version="1.0" encoding="UTF-8"?>\n<!-- docrender XML fixture -->\n<catalog xmlns:dc="http://purl.org/dc/elements/1.1/">\n  <book id="b1" lang="en">\n    <dc:title>Rendering &amp; Fidelity</dc:title>\n    <price currency="USD">29.99</price>\n    <description><![CDATA[Contains <markup> in CDATA]]></description>\n  </book>\n  <book id="b2">\n    <dc:title>The searchable needle phrase</dc:title>\n    <empty/>\n  </book>\n</catalog>\n`);
write('sample.csv', `id,name,city,amount,notes\n1,Alice,"New York, NY",1200.50,"Quoted, with comma"\n2,Bob,London,-45.00,"Line with ""escaped"" quotes"\n3,Chandra,Mumbai,3300,searchable needle phrase\n4,Dmitri,Berlin,0.99,\n` + Array.from({ length: 2000 }, (_, i) => `${i + 5},User ${i + 5},City ${i % 50},${(i * 13.37).toFixed(2)},`).join('\n'));
write('sample.tsv', `country\tcapital\tpopulation\nFrance\tParis\t68000000\nJapan\tTokyo\t124000000\nBrazil\tBrasília\t203000000\n`);
write('sample.yaml', `# docrender YAML fixture\nname: docrender\nformats:\n  - pdf\n  - docx\nsettings:\n  workers: true\n  zoom: 1.25\n  anchors: &base\n    retries: 3\n  derived:\n    <<: *base\n    timeout: 30\nnote: searchable needle phrase\n---\nsecond: document\n`);
write('sample.html', `<!doctype html><html><head><title>HTML fixture</title><style>body{font-family:sans-serif;margin:2em}h1{color:#1f4e79}.box{padding:1em;background:#eef3fb;border-radius:8px}</style></head><body><h1>HTML fixture</h1><p class="box">Styled content rendered in a sandbox. The searchable needle phrase.</p><script>document.body.innerHTML='SCRIPT RAN'</script><a href="https://example.org">External link</a></body></html>`);
write('sample.png', sunset);
write('sample.svg', `<svg xmlns="http://www.w3.org/2000/svg" width="240" height="160" viewBox="0 0 240 160"><rect width="240" height="160" rx="16" fill="#1f4e79"/><circle cx="80" cy="80" r="44" fill="#f5a524"/><text x="140" y="88" fill="#fff" font-family="sans-serif" font-size="22">SVG</text><script>alert(1)</script></svg>`);
write('unknown.bin', Uint8Array.from({ length: 512 }, (_, i) => (i * 31 + 7) & 0xff));
console.log('done');
