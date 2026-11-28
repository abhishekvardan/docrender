// Legacy binary Office (Word 97-2003 .doc, PowerPoint 97-2003 .ppt) — in-browser fallback.
// Full-fidelity layout of these formats requires a layout engine (LibreOffice/ONLYOFFICE): use
// the conversion adapter for that. Without a conversion service we still recover the content
// natively from the Compound File:
//   .doc — MS-DOC piece table (CLX/PlcPcd), compressed (CP-1252) and Unicode pieces, field
//          codes vs. results, paragraph/line/page/cell marks → paragraphs, pages, table cells.
//   .ppt — MS-PPT record tree: SlideListWithText / Slide containers, TextHeaderAtom roles
//          (title/body/notes), TextChars/TextBytes atoms → one card per slide, plus notes.
import type { AdapterDocument, RenderAdapter } from '../core/types';
import { CompoundFile } from '../core/cfb';
import { PageTracker, el } from '../core/paging';

import { decodeWindows1252 } from '../core/encoding';
const cp1252 = { decode: decodeWindows1252 };
const utf16 = new TextDecoder('utf-16le');

export interface DocText { text: string; footnotes?: string; headers?: string }

export function extractDocText(cfb: CompoundFile): DocText {
  const wd = cfb.stream('WordDocument');
  if (!wd) throw new Error('WordDocument stream missing');
  const v = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  if (v.getUint16(0, true) !== 0xa5ec) throw new Error('Not a Word 97+ document (Word 6/95 files are not supported)');
  const flags = v.getUint16(0x0a, true);
  if (flags & 0x0100) throw new Error('Document is encrypted (password-protected)');
  const table = cfb.stream(flags & 0x0200 ? '1Table' : '0Table');
  if (!table) throw new Error('Table stream missing');
  let o = 32;
  const csw = v.getUint16(o, true); o += 2 + csw * 2;
  const cslw = v.getUint16(o, true); const lw = o + 2; o += 2 + cslw * 4;
  const ccpText = v.getInt32(lw + 3 * 4, true);
  const ccpFtn = v.getInt32(lw + 4 * 4, true);
  const ccpHdd = v.getInt32(lw + 5 * 4, true);
  o += 2; // cbRgFcLcb
  const fcClx = v.getUint32(o + 33 * 8, true), lcbClx = v.getUint32(o + 33 * 8 + 4, true);
  const tv = new DataView(table.buffer, table.byteOffset, table.byteLength);
  let p = fcClx;
  const end = fcClx + lcbClx;
  while (p < end && table[p] === 0x01) p += 3 + tv.getUint16(p + 1, true); // skip Prc
  if (table[p] !== 0x02) throw new Error('Piece table (Pcdt) not found');
  const lcb = tv.getUint32(p + 1, true);
  const plc = p + 5;
  const n = (lcb - 4) / 12;
  const cps: number[] = []; for (let i = 0; i <= n; i++) cps.push(tv.getUint32(plc + i * 4, true));
  let all = '';
  for (let i = 0; i < n; i++) {
    const pcd = plc + (n + 1) * 4 + i * 8;
    const fcRaw = tv.getUint32(pcd + 2, true);
    const compressed = (fcRaw & 0x40000000) !== 0;
    const fc = fcRaw & 0x3fffffff;
    const len = cps[i + 1] - cps[i];
    all += compressed ? cp1252.decode(wd.subarray(fc / 2, fc / 2 + len)) : utf16.decode(wd.subarray(fc, fc + len * 2));
  }
  return { text: all.slice(0, ccpText), footnotes: ccpFtn > 0 ? all.slice(ccpText, ccpText + ccpFtn) : undefined, headers: ccpHdd > 0 ? all.slice(ccpText + ccpFtn, ccpText + ccpFtn + ccpHdd) : undefined };
}

/** Strip field codes (keep results) and normalise special characters. */
export function cleanWordText(t: string): string {
  let out = '';
  const stack: ('code' | 'result')[] = [];
  for (const ch of t) {
    const c = ch.charCodeAt(0);
    if (c === 0x13) { stack.push('code'); continue; }
    if (c === 0x14) { if (stack.length) stack[stack.length - 1] = 'result'; continue; }
    if (c === 0x15) { stack.pop(); continue; }
    if (stack.includes('code')) continue;
    if (c === 0x01 || c === 0x08 || c === 0x02 || c === 0x05) continue; // pictures, drawn objects, note refs, annotations
    if (c === 0x1e) { out += '‑'; continue; }
    if (c === 0x1f) continue;
    if (c === 0x0b) { out += '\n'; continue; }
    out += ch;
  }
  return out;
}

function renderWord(text: string): { pages: HTMLElement[] } {
  const pages: HTMLElement[] = [];
  let page = el('div', { class: 'dr-page dr-legacy-page', 'data-page-index': 0 });
  pages.push(page);
  let table: HTMLTableElement | null = null, row: HTMLTableRowElement | null = null;
  for (const raw of text.split('\r')) {
    const parts = raw.split('\f');
    parts.forEach((part, k) => {
      if (k > 0) { page = el('div', { class: 'dr-page dr-legacy-page', 'data-page-index': pages.length }); pages.push(page); table = null; }
      if (part.includes('\x07')) {
        // cell marks: a paragraph ending in \x07 is a cell; an empty cell-mark-only paragraph ends the row
        if (!table) { table = el('table', { class: 'dr-legacy-table' }); page.append(table); row = null; }
        const cells = part.split('\x07');
        for (let c = 0; c < cells.length - 1; c++) {
          if (!row) { row = el('tr'); table.append(row); }
          if (cells[c] === '' && c === cells.length - 2 && row.childElementCount) { row = null; continue; }
          row.append(el('td', {}, cells[c]));
        }
        return;
      }
      table = null; row = null;
      const p = el('p', { class: 'dr-legacy-p' });
      for (const [i, line] of part.split('\n').entries()) { if (i) p.append(el('br')); p.append(line); }
      if (!part) p.append(el('br'));
      page.append(p);
    });
  }
  return { pages };
}

// ---- PPT ------------------------------------------------------------------------------------

interface PptSlide { title: string[]; body: string[]; other: string[]; notes: string[] }

export function extractPptText(cfb: CompoundFile): PptSlide[] {
  const s = cfb.stream('PowerPoint Document');
  if (!s) throw new Error('PowerPoint Document stream missing');
  if (cfb.has('EncryptedSummary')) throw new Error('Presentation is encrypted (password-protected)');
  const v = new DataView(s.buffer, s.byteOffset, s.byteLength);
  const slides: PptSlide[] = [];
  const notes: string[][] = [];
  const fromList: PptSlide[] = [];
  let listInstance = -1;
  let cur: PptSlide | undefined;
  let curNotes: string[] | undefined;
  let role = 1;
  const slideContainers: PptSlide[] = [];
  let inSlide: PptSlide | undefined;
  const walk = (start: number, endPos: number, depth: number) => {
    let p = start;
    while (p + 8 <= endPos) {
      const verInst = v.getUint16(p, true), type = v.getUint16(p + 2, true), len = v.getUint32(p + 4, true);
      const ver = verInst & 0xf, inst = verInst >> 4;
      const body = p + 8, next = body + len;
      if (next > s.length || len < 0) break;
      if (type === 0x0ff0) { listInstance = inst; walk(body, next, depth + 1); listInstance = -1; cur = undefined; curNotes = undefined; }
      else if (type === 0x03f3 && listInstance >= 0) { // SlidePersistAtom
        if (listInstance === 0) { cur = { title: [], body: [], other: [], notes: [] }; fromList.push(cur); }
        else if (listInstance === 2) { curNotes = []; notes.push(curNotes); }
        else { cur = undefined; curNotes = undefined; }
      }
      else if (type === 0x0f9f) role = v.getUint32(body, true); // TextHeaderAtom
      else if (type === 0x0fa0 || type === 0x0fa8) {
        const t = (type === 0x0fa0 ? utf16.decode(s.subarray(body, next)) : cp1252.decode(s.subarray(body, next))).replace(/\r/g, '\n').replace(/\x0b/g, '\n').trim();
        if (t && t !== '*') {
          if (listInstance === 0 && cur) (role === 0 || role === 6 ? cur.title : role === 1 || role === 5 || role === 7 ? cur.body : cur.other).push(t);
          else if (listInstance === 2 && curNotes) curNotes.push(t);
          else if (inSlide) (role === 0 || role === 6 ? inSlide.title : inSlide.body).push(t);
        }
      }
      else if (type === 0x03ee && listInstance < 0) { // Slide container (text stored in shapes)
        const prev = inSlide;
        inSlide = { title: [], body: [], other: [], notes: [] };
        slideContainers.push(inSlide);
        walk(body, next, depth + 1);
        inSlide = prev;
      }
      else if (ver === 0xf && depth < 30) walk(body, next, depth + 1);
      p = next;
    }
  };
  walk(0, s.length, 0);
  // Prefer the slide list (canonical order); merge text that only exists inside slide shapes.
  const base = fromList.length ? fromList : slideContainers;
  base.forEach((sl, i) => {
    const extra = slideContainers[i];
    if (extra && fromList.length) for (const t of [...extra.title, ...extra.body]) if (![...sl.title, ...sl.body, ...sl.other].includes(t)) sl.body.push(t);
    sl.notes = notes[i] ?? [];
    slides.push(sl);
  });
  return slides;
}

export const legacyDocAdapter: RenderAdapter = {
  id: 'legacy-doc-text',
  name: 'Word 97-2003 text recovery',
  formats: ['doc'],
  fidelity: 'text',
  async render(ctx): Promise<AdapterDocument> {
    const cfb = new CompoundFile(await ctx.source.bytes());
    const d = extractDocText(cfb);
    ctx.warn('Legacy .doc shown as recovered text: formatting, images and exact layout need a conversion service (see conversionEndpoint).');
    const { pages } = renderWord(cleanWordText(d.text));
    if (d.footnotes?.trim()) { const f = el('div', { class: 'dr-legacy-notes' }, el('h4', {}, 'Notes'), cleanWordText(d.footnotes).replace(/\r/g, '\n')); pages[pages.length - 1].append(f); }
    const list = el('div', { class: 'dr-pages' });
    list.append(...pages);
    ctx.container.classList.add('dr-paged');
    ctx.container.append(list);
    const tracker = new PageTracker(ctx.container, () => pages);
    return { pageCount: pages.length, getCurrentPage: () => tracker.page, onPageChange: (cb) => tracker.onChange(cb), goToPage: (i) => tracker.goTo(i), destroy() { tracker.destroy(); list.remove(); } };
  },
};

export const legacyPptAdapter: RenderAdapter = {
  id: 'legacy-ppt-text',
  name: 'PowerPoint 97-2003 content recovery',
  formats: ['ppt'],
  fidelity: 'text',
  async render(ctx): Promise<AdapterDocument> {
    const slides = extractPptText(new CompoundFile(await ctx.source.bytes()));
    if (!slides.length) throw new Error('No slides found');
    ctx.warn('Legacy .ppt shown as recovered slide text: shapes, images and layout need a conversion service (see conversionEndpoint).');
    const list = el('div', { class: 'dr-pages dr-slide-list' });
    const frames = slides.map((s, i) => {
      const f = el('div', { class: 'dr-page dr-legacy-slide', 'data-page-index': i, role: 'region', 'aria-label': `Slide ${i + 1}` });
      f.append(el('div', { class: 'dr-legacy-slide-no' }, String(i + 1)));
      for (const t of s.title) f.append(el('h2', {}, t));
      const ul = el('ul');
      for (const t of [...s.body, ...s.other]) for (const line of t.split('\n')) if (line.trim()) ul.append(el('li', {}, line));
      if (ul.childElementCount) f.append(ul);
      if (s.notes.length) f.append(el('div', { class: 'dr-notes' }, s.notes.join('\n')));
      list.append(f);
      return f;
    });
    ctx.container.classList.add('dr-paged', 'dr-slides');
    ctx.container.append(list);
    const tracker = new PageTracker(ctx.container, () => frames);
    return {
      pageCount: frames.length, pageUnit: 'slide', pageLabels: slides.map((s, i) => s.title[0] ?? `Slide ${i + 1}`),
      outline: slides.map((s, i) => ({ title: s.title[0] ?? `Slide ${i + 1}`, page: i })),
      getCurrentPage: () => tracker.page, onPageChange: (cb) => tracker.onChange(cb), goToPage: (i) => tracker.goTo(i),
      destroy() { tracker.destroy(); list.remove(); },
    };
  },
};
