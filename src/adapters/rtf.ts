// RTF 1.x renderer. Tokenises the RTF stream and builds paginated HTML preserving: code pages
// (\ansicpg, \fcharset incl. DBCS), \u Unicode with \uc skip, fonts, sizes, colours, highlight,
// bold/italic/underline/strike/caps, super/subscript, paragraph alignment, indents, spacing, line
// spacing, tabs, lists (\listtext/\pntext), tables (\trowd/\cellx/\cell/\row, merged cells,
// borders, shading), pictures (PNG/JPEG/EMF-detected), hyperlinks (HYPERLINK fields), page size &
// margins, explicit page breaks, and document info (title/author).
import type { AdapterDocument, RenderAdapter } from '../core/types';
import { PageTracker, el } from '../core/paging';
import { cssFont } from './ooxml/fonts';
import { decodeWindows1252 } from '../core/encoding';

const CHARSET: Record<number, string> = { 0: 'windows-1252', 1: 'windows-1252', 2: 'symbol', 77: 'macintosh', 128: 'shift_jis', 129: 'euc-kr', 130: 'johab', 134: 'gbk', 136: 'big5', 161: 'windows-1253', 162: 'windows-1254', 163: 'windows-1258', 177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 222: 'windows-874', 238: 'windows-1250', 255: 'ibm437' };
const CPG: Record<number, string> = { 437: 'ibm437', 850: 'ibm850', 852: 'ibm852', 866: 'ibm866', 874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 1250: 'windows-1250', 1251: 'windows-1251', 1252: 'windows-1252', 1253: 'windows-1253', 1254: 'windows-1254', 1255: 'windows-1255', 1256: 'windows-1256', 1257: 'windows-1257', 1258: 'windows-1258', 10000: 'macintosh', 65001: 'utf-8' };

interface CharFmt { b: boolean; i: boolean; ul: boolean; strike: boolean; caps: boolean; scaps: boolean; v: boolean; fs: number; f: number; cf: number; cb: number; sup: 0 | 1 | -1; uc: number }
interface ParFmt { align: 'left' | 'center' | 'right' | 'justify'; li: number; ri: number; fi: number; sb: number; sa: number; sl: number; slmult: boolean; intbl: boolean; keep?: boolean }
interface State { cf: CharFmt; pf: ParFmt; dest: string | null; skip: boolean }

const tw = (t: number) => t / 15; // twips → px

const defaultChar = (): CharFmt => ({ b: false, i: false, ul: false, strike: false, caps: false, scaps: false, v: false, fs: 24, f: -1, cf: 0, cb: 0, sup: 0, uc: 1 });
const defaultPar = (): ParFmt => ({ align: 'left', li: 0, ri: 0, fi: 0, sb: 0, sa: 0, sl: 0, slmult: false, intbl: false });

const IGNORE_DEST = new Set(['header', 'footer', 'headerl', 'headerr', 'headerf', 'footerl', 'footerr', 'footerf', 'footnote', 'annotation', 'atnid', 'atnauthor', 'bkmkstart', 'bkmkend', 'xe', 'tc', 'rxe', 'stylesheet', 'listtable', 'listoverridetable', 'revtbl', 'rsidtbl', 'generator', 'themedata', 'colorschememapping', 'datastore', 'latentstyles', 'xmlnstbl', 'pgdsctbl', 'filetbl', 'mmathPr', 'pnseclvl', 'objdata', 'shppict-skip', 'nonshppict', 'fldinst-skip', 'datafield', 'docvar', 'userprops', 'shpinst', 'sp', 'sn', 'sv', 'wgrffmtfilter', 'fchars', 'lchars', 'pnlvlblt', 'pntxtb', 'pntxta', 'listpicture', 'blipuid', 'passwordhash', 'ftnsep', 'ftnsepc', 'aftnsep', 'aftnsepc', 'mmath', 'ud' ]);

export function rtfToHtml(src: string, warn: (m: string) => void = () => {}): { pages: HTMLElement[]; meta: Record<string, string>; page: { w: number; h: number; m: [number, number, number, number] } } {
  let i = 0;
  const n = src.length;
  let codepage = 'windows-1252';
  const fonts: Record<number, { name: string; charset?: number }> = {};
  const colors: (string | undefined)[] = [];
  const meta: Record<string, string> = {};
  const page = { w: 12240, h: 15840, m: [1440, 1800, 1440, 1800] as [number, number, number, number] }; // twips: top, right, bottom, left
  let st: State = { cf: defaultChar(), pf: defaultPar(), dest: null, skip: false };
  const stack: State[] = [];
  let deff = 0;

  const pages: HTMLElement[] = [];
  let cur = el('div', { class: 'dr-rtf-body' });
  pages.push(cur);
  let para: HTMLElement | null = null;
  let pendingBytes: number[] = [];
  let ucSkip = 0;

  // destination buffers
  let fontBuf = '', fontNum = 0, fontCharset: number | undefined;
  let colorR = 0, colorG = 0, colorB = 0, colorSet = false;
  let infoKey = '', infoBuf = '';
  let pictHex: string[] = [], pictType = '', pictW = 0, pictH = 0, pictGW = 0, pictGH = 0, pictScX = 100, pictScY = 100;
  let fldInst = '';
  const fldLinks: (string | undefined)[] = [];
  const fieldDepths: number[] = [];

  // table state
  let row: { cells: number[]; merge: ('first' | 'cont' | 'v-first' | 'v-cont' | undefined)[]; shade: (string | undefined)[]; borders: boolean[] } = { cells: [], merge: [], shade: [], borders: [] };
  let pendingCellShade: string | undefined; let pendingMerge: 'first' | 'cont' | 'v-first' | 'v-cont' | undefined; let pendingBorder = false;
  let table: HTMLTableElement | null = null;
  let tr: HTMLTableRowElement | null = null;
  let cell: HTMLTableCellElement | null = null;
  const vMergeAnchors: Record<number, HTMLTableCellElement> = {};

  const decoder = (cs: string): { decode(b: Uint8Array): string } => { if (cs === 'windows-1252') return { decode: decodeWindows1252 }; try { return new TextDecoder(cs); } catch { return { decode: decodeWindows1252 }; } };
  const fontEnc = () => { const f = fonts[st.cf.f >= 0 ? st.cf.f : deff]; return f?.charset !== undefined && CHARSET[f.charset] && CHARSET[f.charset] !== 'symbol' ? CHARSET[f.charset] : codepage; };

  const flushBytes = () => {
    if (!pendingBytes.length) return;
    const s = decoder(fontEnc()).decode(new Uint8Array(pendingBytes));
    pendingBytes = [];
    emitText(s);
  };

  const container = () => cell ?? cur;
  const ensurePara = () => {
    if (para) return para;
    para = el('p', { class: 'dr-rtf-p' });
    const pf = st.pf;
    let css = `text-align:${pf.align};`;
    if (pf.li) css += `margin-left:${tw(pf.li)}px;`;
    if (pf.ri) css += `margin-right:${tw(pf.ri)}px;`;
    if (pf.fi) css += `text-indent:${tw(pf.fi)}px;`;
    css += `margin-top:${tw(pf.sb)}px;margin-bottom:${tw(pf.sa)}px;`;
    if (pf.sl) css += pf.slmult ? `line-height:${(Math.abs(pf.sl) / 240) * 1.15};` : `line-height:${tw(Math.abs(pf.sl))}px;`;
    para.style.cssText = css;
    if (pf.intbl && !cell) startCell();
    (cell ?? cur).append(para);
    return para;
  };

  const startCell = () => {
    if (!table) { table = el('table', { class: 'dr-rtf-table' }); cur.append(table); }
    if (!tr) { tr = el('tr'); table.append(tr); }
    cell = el('td');
    tr.append(cell);
  };

  let lastSpan: HTMLElement | null = null;
  let lastSpanKey = '';
  const emitText = (s: string) => {
    if (!s) return;
    const dest = st.dest;
    if (dest === 'fonttbl') { fontBuf += s; return; }
    if (dest === 'info-field') { infoBuf += s; return; }
    if (dest === 'fldinst') { fldInst += s; return; }
    if (dest === 'pict' || st.skip) return;
    if (st.cf.v) return; // hidden text
    const p = ensurePara();
    const c = st.cf;
    const key = JSON.stringify(c) + (fldLinks[fldLinks.length - 1] ?? '');
    // Merge with the previous run when formatting is identical and it is still the last node.
    if (lastSpan && key === lastSpanKey && (p.lastChild === lastSpan || p.lastChild === lastSpan.parentElement)) { lastSpan.textContent += s; return; }
    const span = el('span');
    let css = `font-size:${(c.fs / 2) * (96 / 72)}px;`;
    const f = fonts[c.f >= 0 ? c.f : deff];
    if (f) css += `font-family:${cssFont(f.name)};`;
    if (c.b) css += 'font-weight:700;';
    if (c.i) css += 'font-style:italic;';
    const deco = [c.ul ? 'underline' : '', c.strike ? 'line-through' : ''].filter(Boolean).join(' ');
    if (deco) css += `text-decoration:${deco};`;
    if (c.caps) css += 'text-transform:uppercase;';
    if (c.scaps) css += 'font-variant:small-caps;';
    if (c.cf && colors[c.cf]) css += `color:${colors[c.cf]};`;
    if (c.cb && colors[c.cb]) css += `background:${colors[c.cb]};`;
    if (c.sup) css += `vertical-align:${c.sup > 0 ? 'super' : 'sub'};font-size:${(c.fs / 2) * (96 / 72) * 0.7}px;`;
    span.style.cssText = css;
    span.textContent = s;
    const link = fldLinks[fldLinks.length - 1];
    if (link) { const a = el('a', { href: link, target: link.startsWith('#') ? undefined : '_blank', rel: 'noopener noreferrer' }); a.append(span); p.append(a); }
    else p.append(span);
    lastSpan = span; lastSpanKey = key;
  };

  const endPara = () => {
    flushBytes();
    if (!para) { const p = ensurePara(); p.append(el('br')); }
    para = null; lastSpan = null;
  };

  const ctrl = (word: string, param: number | undefined, hasParam: boolean) => {
    const P = param ?? 0;
    // destinations
    switch (word) {
      case 'fonttbl': st.dest = 'fonttbl'; return;
      case 'colortbl': st.dest = 'colortbl'; colorSet = false; return;
      case 'info': st.dest = 'info'; return;
      case 'title': case 'author': case 'subject': case 'keywords': case 'company': case 'operator': case 'doccomm': if (st.dest === 'info' || st.dest === 'info-field') { st.dest = 'info-field'; infoKey = word; infoBuf = ''; } else st.skip = true; return;
      case 'pict': st.dest = 'pict'; pictHex = []; pictType = ''; pictW = pictH = pictGW = pictGH = 0; pictScX = pictScY = 100; return;
      case 'field': fldLinks.push(undefined); fieldDepths.push(stack.length); return;
      case 'fldinst': st.dest = 'fldinst'; fldInst = ''; return;
      case 'fldrslt': st.dest = null; { const m = fldInst.match(/HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/i); if (m) fldLinks[fldLinks.length - 1] = /\\l/.test(fldInst) ? `#${m[1]}` : m[1]; } return;
      case 'listtext': case 'pntext': return; // list number/bullet text is emitted inline
      case 'shppict': return; // keep picture inside
      case 'nonshppict': st.skip = true; return;
    }
    if (IGNORE_DEST.has(word)) { st.skip = true; return; }
    if (st.dest === 'pict') {
      if (word === 'pngblip') pictType = 'image/png'; else if (word === 'jpegblip') pictType = 'image/jpeg'; else if (word === 'emfblip') pictType = 'image/emf'; else if (word === 'wmetafile') pictType = 'image/wmf'; else if (word === 'dibitmap' || word === 'wbitmap') pictType = 'image/bmp';
      else if (word === 'picw') pictW = P; else if (word === 'pich') pictH = P; else if (word === 'picwgoal') pictGW = P; else if (word === 'pichgoal') pictGH = P; else if (word === 'picscalex') pictScX = P; else if (word === 'picscaley') pictScY = P;
      return;
    }
    if (st.dest === 'fonttbl') {
      if (word === 'f') { fontNum = P; fontBuf = ''; fontCharset = undefined; } else if (word === 'fcharset') fontCharset = P;
      return;
    }
    if (st.dest === 'colortbl') {
      if (word === 'red') { colorR = P; colorSet = true; } else if (word === 'green') { colorG = P; colorSet = true; } else if (word === 'blue') { colorB = P; colorSet = true; }
      return;
    }
    const c = st.cf, pf = st.pf;
    switch (word) {
      case 'ansicpg': codepage = CPG[P] ?? codepage; break;
      case 'mac': codepage = 'macintosh'; break;
      case 'pc': codepage = 'ibm437'; break;
      case 'pca': codepage = 'ibm850'; break;
      case 'deff': deff = P; break;
      case 'paperw': page.w = P; break; case 'paperh': page.h = P; break;
      case 'margt': page.m[0] = P; break; case 'margr': page.m[1] = P; break; case 'margb': page.m[2] = P; break; case 'margl': page.m[3] = P; break;
      case 'par': endPara(); break;
      case 'line': flushBytes(); ensurePara().append(el('br')); lastSpan = null; break;
      case 'tab': flushBytes(); emitText('\t'); break;
      case 'page': endPara(); cur = el('div', { class: 'dr-rtf-body' }); pages.push(cur); table = null; tr = null; break;
      case 'sect': endPara(); break;
      case 'pard': flushBytes(); st.pf = defaultPar(); break;
      case 'plain': flushBytes(); st.cf = { ...defaultChar(), uc: c.uc }; break;
      case 'b': flushBytes(); c.b = !hasParam || P !== 0; break;
      case 'i': flushBytes(); c.i = !hasParam || P !== 0; break;
      case 'ul': case 'uld': case 'uldb': case 'ulw': case 'uldash': case 'ulwave': case 'ulth': flushBytes(); c.ul = !hasParam || P !== 0; break;
      case 'ulnone': flushBytes(); c.ul = false; break;
      case 'strike': case 'striked': flushBytes(); c.strike = !hasParam || P !== 0; break;
      case 'caps': flushBytes(); c.caps = !hasParam || P !== 0; break;
      case 'scaps': flushBytes(); c.scaps = !hasParam || P !== 0; break;
      case 'v': flushBytes(); c.v = !hasParam || P !== 0; break;
      case 'fs': flushBytes(); c.fs = P || 24; break;
      case 'f': flushBytes(); c.f = P; break;
      case 'cf': flushBytes(); c.cf = P; break;
      case 'cb': case 'highlight': case 'chcbpat': flushBytes(); c.cb = P; break;
      case 'super': flushBytes(); c.sup = 1; break;
      case 'sub': flushBytes(); c.sup = -1; break;
      case 'nosupersub': flushBytes(); c.sup = 0; break;
      case 'up': flushBytes(); c.sup = P > 0 ? 1 : 0; break;
      case 'dn': flushBytes(); c.sup = P > 0 ? -1 : 0; break;
      case 'uc': c.uc = P; break;
      case 'u': { flushBytes(); emitText(String.fromCharCode(P < 0 ? P + 65536 : P)); ucSkip = c.uc; break; }
      case 'ql': pf.align = 'left'; break; case 'qc': pf.align = 'center'; break; case 'qr': pf.align = 'right'; break; case 'qj': case 'qd': pf.align = 'justify'; break;
      case 'li': pf.li = P; break; case 'ri': pf.ri = P; break; case 'fi': pf.fi = P; break;
      case 'sb': pf.sb = P; break; case 'sa': pf.sa = P; break; case 'sl': pf.sl = P; break; case 'slmult': pf.slmult = P === 1; break;
      case 'intbl': pf.intbl = true; break;
      case 'emdash': emitText('—'); break; case 'endash': emitText('–'); break; case 'bullet': emitText('•'); break;
      case 'lquote': emitText('‘'); break; case 'rquote': emitText('’'); break; case 'ldblquote': emitText('“'); break; case 'rdblquote': emitText('”'); break;
      case 'emspace': emitText(' '); break; case 'enspace': emitText(' '); break; case 'qmspace': emitText(' '); break;
      // tables
      case 'trowd': row = { cells: [], merge: [], shade: [], borders: [] }; pendingCellShade = undefined; pendingMerge = undefined; pendingBorder = false; break;
      case 'clcbpat': case 'clcbpatraw': pendingCellShade = colors[P]; break;
      case 'clmgf': pendingMerge = 'first'; break; case 'clmrg': pendingMerge = 'cont'; break;
      case 'clvmgf': pendingMerge = 'v-first'; break; case 'clvmrg': pendingMerge = 'v-cont'; break;
      case 'clbrdrt': case 'clbrdrb': case 'clbrdrl': case 'clbrdrr': pendingBorder = true; break;
      case 'cellx': row.cells.push(P); row.merge.push(pendingMerge); row.shade.push(pendingCellShade); row.borders.push(pendingBorder); pendingMerge = undefined; pendingCellShade = undefined; pendingBorder = false; break;
      case 'cell': {
        flushBytes();
        if (!cell) startCell();
        para = null; lastSpan = null;
        const idx = tr!.children.length - 1;
        const prevX = idx > 0 ? row.cells[idx - 1] : 0;
        const width = (row.cells[idx] ?? prevX + 1440) - prevX;
        cell!.style.width = `${tw(width)}px`;
        if (row.shade[idx]) cell!.style.background = row.shade[idx]!;
        if (row.borders[idx]) cell!.classList.add('dr-rtf-bordered');
        const mg = row.merge[idx];
        if (mg === 'v-first') vMergeAnchors[idx] = cell!;
        else if (mg === 'v-cont' && vMergeAnchors[idx]) { vMergeAnchors[idx].rowSpan = (vMergeAnchors[idx].rowSpan || 1) + 1; cell!.remove(); }
        else if (mg === 'cont') { const prev = cell!.previousElementSibling as HTMLTableCellElement | null; if (prev) { prev.colSpan = (prev.colSpan || 1) + 1; for (const ch of Array.from(cell!.childNodes)) prev.append(ch); cell!.remove(); } }
        cell = null;
        break;
      }
      case 'row': flushBytes(); tr = null; cell = null; para = null; if (!hasNextRow()) table = null; break;
      default: break;
    }
  };

  // Lookahead: is the next non-group content another \trowd (same table continues)?
  const hasNextRow = () => /^[\s{}]*\\trowd/.test(src.slice(i, i + 200));

  const endGroupDest = (prev: State) => {
    // called when a group closes; finalize destination content of the closing state
    if (prev.dest === 'info-field' && st.dest !== 'info-field') { meta[infoKey] = infoBuf.trim(); }
    if (prev.dest === 'pict' && st.dest !== 'pict') {
      const hex = pictHex.join('').replace(/[^0-9a-f]/gi, '');
      if (hex.length > 8) {
        const bytes = new Uint8Array(hex.length / 2);
        for (let k = 0; k < bytes.length; k++) bytes[k] = parseInt(hex.substr(k * 2, 2), 16);
        if (pictType === 'image/png' || pictType === 'image/jpeg') {
          const url = URL.createObjectURL(new Blob([bytes], { type: pictType }));
          const w = pictGW ? tw((pictGW * pictScX) / 100) : pictW, h = pictGH ? tw((pictGH * pictScY) / 100) : pictH;
          const img = el('img', { src: url, class: 'dr-rtf-img', style: `width:${w}px;height:${h}px`, alt: '' });
          ensurePara().append(img);
        } else warn(`RTF picture of type ${pictType || 'unknown'} is not renderable in browsers`);
      }
    }
  };

  while (i < n) {
    const ch = src[i];
    if (ch === '{') {
      flushBytes();
      stack.push(st);
      st = { cf: { ...st.cf }, pf: { ...st.pf }, dest: st.dest, skip: st.skip };
      i++;
      // {\*\dest ...} — ignorable destination unless known
      if (src.startsWith('\\*', i)) {
        const m = src.slice(i + 2, i + 40).match(/^\\([a-z]+)/);
        const word = m?.[1];
        if (word !== 'shppict' && word !== 'fldinst' && word !== 'pict' && word !== 'listtext' && word !== 'pntext') st.skip = true;
        i += 2;
      }
      continue;
    }
    if (ch === '}') {
      flushBytes();
      if (st.dest === 'fonttbl' && fontBuf) { const name = fontBuf.replace(/;\s*$/, '').trim(); if (name) fonts[fontNum] = { name, charset: fontCharset }; fontBuf = ''; }
      const closing = st;
      st = stack.pop() ?? { cf: defaultChar(), pf: defaultPar(), dest: null, skip: false };
      endGroupDest(closing);
      // Closing the {\field ...} group ends the hyperlink.
      while (fieldDepths.length && stack.length < fieldDepths[fieldDepths.length - 1]) { fieldDepths.pop(); fldLinks.pop(); lastSpan = null; }
      i++;
      continue;
    }
    if (ch === '\\') {
      const nx = src[i + 1];
      if (nx === '\'') {
        const h = parseInt(src.substr(i + 2, 2), 16);
        i += 4;
        if (ucSkip > 0) { ucSkip--; continue; }
        if (st.skip) continue;
        if (st.dest === 'fonttbl') { fontBuf += String.fromCharCode(h); continue; }
        pendingBytes.push(h);
        continue;
      }
      if (nx && !/[a-zA-Z]/.test(nx)) {
        i += 2;
        if (ucSkip > 0) { ucSkip--; continue; }
        if (st.skip) continue;
        flushBytes();
        if (nx === '~') emitText(' '); else if (nx === '-') { /* optional hyphen */ } else if (nx === '_') emitText('‑');
        else if (nx === '\n' || nx === '\r') { endPara(); }
        else if (nx === '{' || nx === '}' || nx === '\\') emitText(nx);
        continue;
      }
      const m = /^\\([a-zA-Z]{1,32})(-?\d{1,10})? ?/.exec(src.slice(i, i + 48));
      if (!m) { i++; continue; }
      i += m[0].length;
      const word = m[1];
      const hasParam = m[2] !== undefined;
      const param = hasParam ? parseInt(m[2], 10) : undefined;
      if (ucSkip > 0 && word !== 'u') { ucSkip--; continue; }
      if (st.skip && word !== 'fldrslt') continue;
      if (word === 'bin') { i += param ?? 0; continue; }
      ctrl(word, param, hasParam);
      continue;
    }
    if (ch === '\r' || ch === '\n') { i++; continue; }
    // plain text run
    let j = i;
    while (j < n && src[j] !== '\\' && src[j] !== '{' && src[j] !== '}' && src[j] !== '\r' && src[j] !== '\n') j++;
    let text = src.slice(i, j);
    i = j;
    if (ucSkip > 0) { const k = Math.min(ucSkip, text.length); text = text.slice(k); ucSkip -= k; }
    if (st.skip || !text) continue;
    if (st.dest === 'pict') { pictHex.push(text); continue; }
    if (st.dest === 'colortbl') {
      for (const c of text) if (c === ';') { colors.push(colorSet ? `rgb(${colorR},${colorG},${colorB})` : undefined); colorR = colorG = colorB = 0; colorSet = false; }
      continue;
    }
    if (st.dest === 'info') continue;
    flushBytes();
    // Characters in RTF text are single bytes of the current code page.
    if (/[\x80-\xff]/.test(text)) { for (let k = 0; k < text.length; k++) pendingBytes.push(text.charCodeAt(k) & 0xff); flushBytes(); }
    else emitText(text);
  }
  flushBytes();
  if (para === null && !cur.childNodes.length && pages.length > 1) pages.pop();
  return { pages, meta, page };
}

export const rtfAdapter: RenderAdapter = {
  id: 'docrender-rtf',
  name: 'docrender RTF renderer',
  formats: ['rtf'],
  fidelity: 'high',
  priority: 10,
  async render(ctx): Promise<AdapterDocument> {
    // RTF is 7-bit ASCII by spec; decode as latin1 so \'hh and raw 8-bit bytes map 1:1.
    const bytes = await ctx.source.bytes();
    const src = new TextDecoder('latin1').decode(bytes);
    if (!/^\s*\{\\rtf/.test(src)) throw new Error('Not an RTF document');
    const { pages, meta, page } = rtfToHtml(src, (m) => ctx.warn(m));
    const root = ctx.container;
    root.classList.add('dr-paged');
    const list = el('div', { class: 'dr-pages' });
    const pageEls = pages.map((body, k) => {
      const p = el('div', { class: 'dr-page dr-rtf-page', 'data-page-index': k, style: `width:${tw(page.w)}px;min-height:${tw(page.h)}px;padding:${tw(page.m[0])}px ${tw(page.m[1])}px ${tw(page.m[2])}px ${tw(page.m[3])}px` });
      p.append(body);
      list.append(p);
      return p;
    });
    root.append(list);
    const tracker = new PageTracker(root, () => pageEls);
    return {
      pageCount: pageEls.length,
      metadata: meta,
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      contentWidth: () => tw(page.w) + 32,
      destroy() { tracker.destroy(); for (const img of Array.from(list.querySelectorAll('img'))) URL.revokeObjectURL(img.src); list.remove(); },
    };
  },
};

export default rtfAdapter;
