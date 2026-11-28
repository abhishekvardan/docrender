// DOCX (WordprocessingML) → compact text, without a DOM. Headings become `#`, lists `- ` / `1. `,
// tables tab-separated, footnotes `[^n]` with their text at the end, charts as data series,
// images by their description, page headers and footers once. DOC (97-2003) is text recovery.
import { ZipArchive, resolvePath } from '../core/zip';
import { parseXml, root, kid, kids, attr, descendants, textOf, type XNode } from '../core/xml';
import { parseChart } from '../adapters/ooxml/chart';
import { extractDocText } from '../adapters/legacy';
import { CompoundFile } from '../core/cfb';
import { chartLines, clean, tidyText } from './shared';

interface Rel { target: string; type: string }

function relsOf(zip: ZipArchive, part: string): Record<string, Rel> {
  const dir = part.split('/'); const file = dir.pop();
  const xml = zip.text([...dir, '_rels', `${file}.rels`].join('/'));
  const out: Record<string, Rel> = {};
  if (!xml) return out;
  for (const r of kids(root(parseXml(xml)), 'Relationship')) {
    const t = attr(r, 'Target') ?? '';
    out[attr(r, 'Id') ?? ''] = { target: attr(r, 'TargetMode') === 'External' ? t : resolvePath(part || '_', t).replace(/^_\//, '').replace(/^\//, ''), type: (attr(r, 'Type') ?? '').split('/').pop()! };
  }
  return out;
}

export function docxToText(name: string, bytes: Uint8Array, chartDigits: number): string {
  const zip = new ZipArchive(bytes);
  const docPath = Object.values(relsOf(zip, '')).find((r) => r.type === 'officeDocument')?.target.replace(/^\//, '') ?? 'word/document.xml';
  const docXml = zip.text(docPath);
  if (!docXml) throw new Error(`Word document part ${docPath} not found`);
  const rels = relsOf(zip, docPath);
  const relTarget = (type: string) => Object.values(rels).find((r) => r.type === type)?.target;

  // Styles: heading level per style id (built-in "heading N", "Title", or an outline level), and
  // list numbering that comes from the style ("List Bullet") rather than the paragraph.
  const headingOf = new Map<string, number>();
  const styleNum = new Map<string, { numId: string; ilvl: number }>();
  const basedOn = new Map<string, string>();
  const stylesXml = relTarget('styles') ? zip.text(relTarget('styles')!) : undefined;
  if (stylesXml) {
    for (const s of kids(root(parseXml(stylesXml)), 'style')) {
      const id = attr(s, 'w:styleId'); if (!id) continue;
      const nm = (attr(kid(s, 'name'), 'w:val') ?? '').toLowerCase();
      const m = nm.match(/^heading (\d)$/);
      const outline = attr(kid(kid(s, 'pPr'), 'outlineLvl'), 'w:val');
      const np = kid(kid(s, 'pPr'), 'numPr');
      const nid = attr(kid(np, 'numId'), 'w:val');
      if (nid && nid !== '0') styleNum.set(id, { numId: nid, ilvl: Number(attr(kid(np, 'ilvl'), 'w:val') ?? 0) });
      const parent = attr(kid(s, 'basedOn'), 'w:val');
      if (parent) basedOn.set(id, parent);
      if (m) headingOf.set(id, Number(m[1]));
      else if (nm === 'title') headingOf.set(id, 1);
      else if (outline !== undefined && Number(outline) < 9) headingOf.set(id, Number(outline) + 1);
    }
  }

  // Numbering: numId → abstract levels' formats; counters per list.
  const fmtOf = new Map<string, string[]>();
  const numXml = relTarget('numbering') ? zip.text(relTarget('numbering')!) : undefined;
  if (numXml) {
    const r = root(parseXml(numXml));
    const abs = new Map<string, string[]>();
    for (const a of kids(r, 'abstractNum')) abs.set(attr(a, 'w:abstractNumId') ?? '', kids(a, 'lvl').map((l) => attr(kid(l, 'numFmt'), 'w:val') ?? 'bullet'));
    for (const n of kids(r, 'num')) fmtOf.set(attr(n, 'w:numId') ?? '', abs.get(attr(kid(n, 'abstractNumId'), 'w:val') ?? '') ?? []);
  }
  const counters = new Map<string, number[]>();

  // Footnotes and endnotes referenced in the text.
  const notes = new Map<string, string>();
  const usedNotes: string[] = [];
  const extras: string[] = []; // charts, images, text boxes found inside the current paragraph
  for (const type of ['footnotes', 'endnotes']) {
    const xml = relTarget(type) ? zip.text(relTarget(type)!) : undefined;
    if (!xml) continue;
    for (const n of kids(root(parseXml(xml)))) {
      if (attr(n, 'w:type')) continue; // separators
      notes.set(`${type[0]}${attr(n, 'w:id')}`, clean(kids(n, 'p').map((p) => runText(p).text).join(' ')));
    }
  }
  extras.length = 0;

  function drawing(d: XNode) {
    for (const ch of descendants(d, 'chart')) {
      const target = rels[attr(ch, 'r:id') ?? '']?.target;
      const xml = target ? zip.text(target) : undefined;
      if (xml) { extras.push(...chartLines(parseChart(xml), chartDigits)); return; }
    }
    const tx = descendants(d, 'txbxContent');
    if (tx.length) { for (const t of tx) for (const p of kids(t, 'p')) { const s = clean(runText(p).text); if (s) extras.push(s); } return; }
    const pr = descendants(d, 'docPr')[0];
    const descr = clean(attr(pr, 'descr') ?? attr(pr, 'title') ?? '');
    if (descendants(d, 'blip').length || descendants(d, 'imagedata').length) extras.push(`[image${descr ? `: ${descr}` : ''}]`);
  }

  function runText(n: XNode): { text: string } {
    let text = '';
    const walk = (x: XNode) => {
      for (const c of x.children) {
        if (typeof c === 'string') continue;
        switch (c.local) {
          case 't': text += textOf(c); break;
          case 'tab': text += '\t'; break;
          case 'br': case 'cr': text += ' '; break;
          case 'noBreakHyphen': text += '-'; break;
          case 'del': case 'instrText': case 'delText': case 'rPr': case 'pPr': break;
          case 'footnoteReference': case 'endnoteReference': {
            const key = `${c.local[0]}${attr(c, 'w:id')}`;
            if (notes.has(key)) { if (!usedNotes.includes(key)) usedNotes.push(key); text += `[^${usedNotes.indexOf(key) + 1}]`; }
            break;
          }
          case 'drawing': case 'pict': case 'object': drawing(c); break;
          case 'AlternateContent': { const choice = kid(c, 'Choice') ?? kid(c, 'Fallback'); if (choice) walk(choice); break; }
          default: walk(c);
        }
      }
    };
    walk(n);
    return { text };
  }

  const out: string[] = [`# ${name}`];

  // Page headers and footers, once each.
  const furniture = new Set<string>();
  for (const r of Object.values(rels)) {
    if (r.type !== 'header' && r.type !== 'footer') continue;
    const xml = zip.text(r.target);
    if (!xml) continue;
    const t = clean(descendants(root(parseXml(xml)), 'p').map((p) => runText(p).text).join(' '));
    if (t) furniture.add(`${r.type}: ${t}`);
  }
  extras.length = 0;
  out.push(...furniture);

  function paragraph(p: XNode) {
    const pPr = kid(p, 'pPr');
    const text = clean(runText(p).text.replace(/\t/g, ' '));
    const style = attr(kid(pPr, 'pStyle'), 'w:val') ?? '';
    const outline = attr(kid(pPr, 'outlineLvl'), 'w:val');
    const level = headingOf.get(style) ?? (outline !== undefined && Number(outline) < 9 ? Number(outline) + 1 : 0);
    const numPr = kid(pPr, 'numPr');
    // Paragraph numbering wins; otherwise the style's (or an ancestor style's) numbering.
    let list: { numId: string; ilvl: number } | undefined;
    if (numPr) {
      const sn = styleNum.get(style);
      list = { numId: attr(kid(numPr, 'numId'), 'w:val') ?? sn?.numId ?? '', ilvl: Number(attr(kid(numPr, 'ilvl'), 'w:val') ?? sn?.ilvl ?? 0) };
    } else {
      for (let s: string | undefined = style, d = 0; s && d < 10 && !list; s = basedOn.get(s), d++) list = styleNum.get(s);
    }
    if (list?.numId === '0') list = undefined; // numId 0 = numbering explicitly removed
    if (text) {
      if (level) out.push(`${'#'.repeat(Math.min(level + 1, 6))} ${text}`);
      else if (list) {
        const { numId, ilvl } = list;
        const fmt = fmtOf.get(numId)?.[ilvl] ?? 'bullet';
        const cs = counters.get(numId) ?? [];
        cs[ilvl] = (cs[ilvl] ?? 0) + 1; cs.length = ilvl + 1; counters.set(numId, cs);
        out.push(`${'  '.repeat(ilvl)}${fmt === 'bullet' || fmt === 'none' ? '-' : `${cs[ilvl]}.`} ${text}`);
      } else out.push(text);
    }
    if (extras.length) { out.push(...extras); extras.length = 0; }
  }

  function table(t: XNode) {
    for (const tr of kids(t, 'tr')) {
      const cells: string[] = [];
      for (const tc of kids(tr, 'tc')) {
        const tcPr = kid(tc, 'tcPr');
        const vm = kid(tcPr, 'vMerge');
        const merged = vm && attr(vm, 'w:val') !== 'restart';
        cells.push(merged ? '' : clean(descendants(tc, 'p').map((p) => runText(p).text).join(' ')));
        const span = Number(attr(kid(tcPr, 'gridSpan'), 'w:val') ?? 1);
        for (let i = 1; i < span; i++) cells.push('');
      }
      while (cells.length && !cells[cells.length - 1]) cells.pop();
      if (cells.length) out.push(cells.join('\t'));
    }
    if (extras.length) { out.push(...extras); extras.length = 0; }
  }

  const block = (n: XNode) => {
    for (const c of kids(n)) {
      if (c.local === 'p') paragraph(c);
      else if (c.local === 'tbl') table(c);
      else if (c.local === 'sdt') block(kid(c, 'sdtContent') ?? c);
      else if (c.local === 'customXml' || c.local === 'ins') block(c);
    }
  };
  block(kid(root(parseXml(docXml)), 'body')!);

  if (usedNotes.length) {
    out.push('', 'notes:');
    usedNotes.forEach((k, i) => out.push(`[^${i + 1}] ${notes.get(k)}`));
  }
  return out.join('\n');
}

export function docToText(name: string, bytes: Uint8Array): string {
  const d = extractDocText(new CompoundFile(bytes));
  const parts = [`# ${name}`, '(Word 97-2003: text only)'];
  if (d.headers?.trim()) parts.push(`header/footer: ${clean(d.headers)}`);
  parts.push('', tidyText(d.text));
  if (d.footnotes?.trim()) parts.push('', 'notes:', tidyText(d.footnotes));
  return parts.join('\n');
}
