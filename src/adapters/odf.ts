// OpenDocument (ODT text, ODP presentations) — native renderer. ODF formatting properties are
// XSL-FO/SVG/CSS-derived, so every named and automatic style is compiled into a scoped CSS
// class (honouring style:parent-style-name and default styles) and the content tree is mapped
// to semantic HTML. Pagination uses page layout + explicit/soft page breaks (LibreOffice
// writes text:soft-page-break where its layout broke pages). Presentations position
// draw:frame / custom shapes absolutely with their graphic styles, master-page backgrounds and
// master shapes.
import type { AdapterDocument, RenderAdapter } from '../core/types';
import { ZipArchive, UrlPool, mimeFromName } from '../core/zip';
import { parseXml, root, kid, kids, attr, textOf, descendants, type XNode } from '../core/xml';
import { PageTracker, LazyMount, el } from '../core/paging';
import { cssFont } from './ooxml/fonts';
import { presetGeometry } from './ooxml/geometry';

export function lengthPx(v: string | undefined, dflt = 0): number {
  if (!v) return dflt;
  const m = v.trim().match(/^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px|em|%)?$/);
  if (!m) return dflt;
  const n = parseFloat(m[1]);
  switch (m[2]) { case 'cm': return (n * 96) / 2.54; case 'mm': return (n * 96) / 25.4; case 'in': return n * 96; case 'pt': return (n * 96) / 72; case 'pc': return n * 16; case 'em': return n * 16; default: return n; }
}

// ODF property → CSS property (value passes through; lengths are CSS-compatible).
const PASS: Record<string, string> = {
  'fo:font-size': 'font-size', 'fo:font-weight': 'font-weight', 'fo:font-style': 'font-style', 'fo:color': 'color', 'fo:background-color': 'background-color',
  'fo:text-transform': 'text-transform', 'fo:font-variant': 'font-variant', 'fo:letter-spacing': 'letter-spacing', 'fo:text-shadow': 'text-shadow',
  'fo:text-align': 'text-align', 'fo:text-indent': 'text-indent', 'fo:line-height': 'line-height', 'fo:margin-left': 'margin-left', 'fo:margin-right': 'margin-right',
  'fo:margin-top': 'margin-top', 'fo:margin-bottom': 'margin-bottom', 'fo:margin': 'margin', 'fo:padding': 'padding', 'fo:padding-left': 'padding-left', 'fo:padding-right': 'padding-right',
  'fo:padding-top': 'padding-top', 'fo:padding-bottom': 'padding-bottom', 'fo:border': 'border', 'fo:border-left': 'border-left', 'fo:border-right': 'border-right',
  'fo:border-top': 'border-top', 'fo:border-bottom': 'border-bottom', 'style:vertical-align': 'vertical-align', 'style:width': 'width', 'style:column-width': 'width',
  'style:row-height': 'height', 'style:min-row-height': 'min-height', 'fo:min-height': 'min-height', 'fo:hyphenate': '', 'fo:keep-with-next': '', 'fo:widows': 'widows', 'fo:orphans': 'orphans',
};

export class OdfStyles {
  private css: string[] = [];
  private seen = new Set<string>();
  /** family:name → style element */
  private byName = new Map<string, XNode>();
  readonly fontFaces = new Map<string, string>();
  readonly scope: string;
  constructor(docs: (XNode | undefined)[], private media: (p: string) => string | undefined) {
    this.scope = `odf${Math.random().toString(36).slice(2, 7)}`;
    for (const d of docs) {
      for (const ff of descendants(d, 'font-face')) { const n = attr(ff, 'style:name'); const fam = attr(ff, 'svg:font-family'); if (n && fam) this.fontFaces.set(n, fam.replace(/['"]/g, '')); }
      for (const sect of ['styles', 'automatic-styles', 'master-styles']) {
        for (const s of kids(kid(d, sect))) {
          const name = attr(s, 'style:name');
          const fam = attr(s, 'style:family') ?? (s.local === 'list-style' ? 'list' : s.local === 'page-layout' ? 'page-layout' : s.local);
          if (name) this.byName.set(`${fam}:${name}`, s);
          if (s.local === 'default-style') this.byName.set(`${fam}:#default`, s);
        }
      }
    }
  }
  get(family: string, name: string | undefined) { return name ? this.byName.get(`${family}:${name}`) : undefined; }

  /** CSS declarations for a style element's own properties. */
  declarations(s: XNode): string {
    let out = '';
    for (const p of kids(s)) {
      if (!p.local.endsWith('-properties')) continue;
      for (const [k, v] of Object.entries(p.attrs)) {
        const cssProp = PASS[k];
        if (cssProp) { out += `${cssProp}:${k === 'fo:line-height' && /%$/.test(v) ? String(parseFloat(v) / 100 * 1.15) : v};`; continue; }
        switch (k) {
          case 'style:font-name': { const fam = this.fontFaces.get(v) ?? v; out += `font-family:${cssFont(fam)};`; break; }
          case 'fo:font-family': out += `font-family:${cssFont(v)};`; break;
          case 'style:text-underline-style': if (v !== 'none') out += `text-decoration-line:underline;${v === 'dotted' || v === 'dash' ? `text-decoration-style:${v === 'dash' ? 'dashed' : 'dotted'};` : v === 'wave' ? 'text-decoration-style:wavy;' : ''}`; break;
          case 'style:text-line-through-style': if (v !== 'none') out += 'text-decoration-line:line-through;'; break;
          case 'style:text-position': { const t = v.split(/\s+/)[0]; if (t === 'super' || (parseFloat(t) > 0)) out += 'vertical-align:super;font-size:70%;'; else if (t === 'sub' || parseFloat(t) < 0) out += 'vertical-align:sub;font-size:70%;'; break; }
          case 'fo:break-before': if (v === 'page') out += 'break-before:page;'; break;
          case 'style:writing-mode': if (v.startsWith('tb')) out += 'writing-mode:vertical-rl;'; else if (v === 'rl-tb') out += 'direction:rtl;'; break;
          case 'draw:fill-color': if ((p.attrs['draw:fill'] ?? 'solid') === 'solid') out += `background-color:${v};`; break;
          case 'draw:fill': if (v === 'none') out += 'background-color:transparent;'; break;
          case 'style:shadow': if (v !== 'none') out += `box-shadow:${v};`; break;
          case 'fo:wrap-option': if (v === 'no-wrap') out += 'white-space:nowrap;'; break;
          case 'style:border-line-width': break;
          default: break;
        }
      }
      const bg = kid(p, 'background-image');
      const href = attr(bg, 'xlink:href');
      if (href) { const u = this.media(href); if (u) out += `background-image:url("${u}");background-size:cover;`; }
    }
    return out;
  }

  /** Class list for a style (itself + ancestors), compiling CSS on first use. */
  classes(family: string, name: string | undefined): string {
    const out: string[] = [];
    const def = this.byName.get(`${family}:#default`);
    if (def) out.push(this.compile(family, '#default', def));
    const chain: XNode[] = [];
    let cur = this.get(family, name);
    let guard = 0;
    while (cur && guard++ < 20) { chain.unshift(cur); cur = this.get(family, attr(cur, 'style:parent-style-name')); }
    for (const s of chain) out.push(this.compile(family, attr(s, 'style:name')!, s));
    return out.join(' ');
  }

  private compile(family: string, name: string, s: XNode): string {
    const cls = `${this.scope}-${family}-${name}`.replace(/[^a-zA-Z0-9_-]/g, '_');
    if (!this.seen.has(cls)) { this.seen.add(cls); this.css.push(`.${cls}{${this.declarations(s)}}`); }
    return cls;
  }

  styleSheet(): HTMLStyleElement { const st = document.createElement('style'); st.textContent = this.css.join('\n'); return st; }
  refresh(st: HTMLStyleElement) { st.textContent = this.css.join('\n'); }
}

interface OdfCtx {
  styles: OdfStyles; media(p: string): string | undefined; notes: HTMLElement[]; warn(m: string): void; pageBreak(): void;
  /** Current page body for top-level flow (changes on page breaks). */
  topBody?: () => HTMLElement;
}

/** Map ODF text content (inside office:text, cells, text boxes, list items) to HTML. */
export function renderTextContent(nodes: (XNode | string)[], host: HTMLElement, ctx: OdfCtx, listLevel = 0) {
  for (const n of nodes) {
    if (typeof n === 'string') { if (n.trim()) host.append(n); continue; }
    switch (n.local) {
      case 'h': case 'p': {
        const tag = n.local === 'h' ? `h${Math.min(6, Math.max(1, Number(attr(n, 'text:outline-level') ?? 1)))}` : 'p';
        const e = document.createElement(tag);
        e.className = `dr-odf-${n.local} ${ctx.styles.classes('paragraph', attr(n, 'text:style-name'))}`;
        const ps = ctx.styles.get('paragraph', attr(n, 'text:style-name'));
        if (ps && descendants(ps, 'paragraph-properties').some((pp) => attr(pp, 'fo:break-before') === 'page')) ctx.pageBreak();
        inline(n.children, e, ctx);
        if (!e.childNodes.length) e.append(document.createElement('br'));
        currentHost(host, ctx).append(e);
        break;
      }
      case 'list': {
        const ls = attr(n, 'text:style-name');
        const listStyle = ctx.styles.get('list', ls);
        const lvl = kids(listStyle).find((k) => Number(attr(k, 'text:level')) === listLevel + 1);
        const ordered = lvl?.local === 'list-level-style-number';
        const e = document.createElement(ordered ? 'ol' : 'ul');
        e.className = 'dr-odf-list';
        if (lvl?.local === 'list-level-style-bullet') { const ch = attr(lvl, 'text:bullet-char'); if (ch) e.style.listStyleType = `"${ch === '' || /[-]/.test(ch) ? '•' : ch} "`; }
        if (ordered) { const f = attr(lvl, 'style:num-format') ?? '1'; e.style.listStyleType = f === 'a' ? 'lower-alpha' : f === 'A' ? 'upper-alpha' : f === 'i' ? 'lower-roman' : f === 'I' ? 'upper-roman' : 'decimal'; const sv = attr(lvl, 'text:start-value'); if (sv) (e as HTMLOListElement).start = Number(sv); }
        if (lvl?.local === 'list-level-style-number' && !attr(lvl, 'style:num-format')) e.style.listStyleType = 'none';
        for (const it of kids(n)) {
          if (it.local !== 'list-item' && it.local !== 'list-header') continue;
          const li = document.createElement('li');
          if (it.local === 'list-header') li.style.listStyleType = 'none';
          renderTextContent(it.children, li, { ...ctx, pageBreak: () => {}, topBody: undefined }, listLevel + 1);
          e.append(li);
        }
        currentHost(host, ctx).append(e);
        break;
      }
      case 'table': currentHost(host, ctx).append(renderTable(n, ctx)); break;
      case 'section': case 'index-body': case 'table-of-content': case 'alphabetical-index': case 'illustration-index': case 'bibliography': {
        const body = n.local === 'section' || n.local === 'index-body' ? n : kid(n, 'index-body');
        if (body) renderTextContent(body.children, host, ctx, listLevel);
        break;
      }
      case 'soft-page-break': ctx.pageBreak(); break;
      case 'frame': case 'custom-shape': case 'rect': case 'ellipse': case 'g': { const f = frame(n, ctx); if (f) currentHost(host, ctx).append(f); break; }
      case 'sequence-decls': case 'variable-decls': case 'user-field-decls': case 'tracked-changes': case 'forms': case 'bookmark': case 'bookmark-start': case 'bookmark-end': break;
      default: if (n.children.length) renderTextContent(n.children, host, ctx, listLevel);
    }
  }
}

// Top-level flow follows page breaks; nested hosts (cells, lists, text boxes) keep their element.
function currentHost(host: HTMLElement, ctx: OdfCtx) { return host.dataset.odfTop === '1' && ctx.topBody ? ctx.topBody() : host; }

function inline(nodes: (XNode | string)[], host: HTMLElement, ctx: OdfCtx) {
  for (const n of nodes) {
    if (typeof n === 'string') { host.append(n.replace(/\s+/g, ' ')); continue; }
    switch (n.local) {
      case 'span': { const s = document.createElement('span'); s.className = ctx.styles.classes('text', attr(n, 'text:style-name')); inline(n.children, s, ctx); host.append(s); break; }
      case 'a': { const a = document.createElement('a'); const href = attr(n, 'xlink:href') ?? '#'; a.href = /^(javascript|data|vbscript):/i.test(href) ? '#' : href; if (!href.startsWith('#')) { a.target = '_blank'; a.rel = 'noopener noreferrer'; } inline(n.children, a, ctx); host.append(a); break; }
      case 's': host.append(' '.repeat(Number(attr(n, 'text:c') ?? 1))); break;
      case 'tab': host.append(Object.assign(document.createElement('span'), { className: 'dr-tab', textContent: '\t' })); break;
      case 'line-break': host.append(document.createElement('br')); break;
      case 'soft-page-break': break;
      case 'note': {
        const cit = textOf(kid(n, 'note-citation')) || String(ctx.notes.length + 1);
        const sup = document.createElement('sup'); sup.className = 'dr-odf-noteref'; sup.textContent = cit; host.append(sup);
        const body = document.createElement('div'); body.className = 'dr-odf-note'; body.dataset.cit = cit;
        renderTextContent(kid(n, 'note-body')?.children ?? [], body, { ...ctx, pageBreak: () => {}, topBody: undefined });
        ctx.notes.push(body);
        break;
      }
      case 'frame': case 'custom-shape': { const f = frame(n, ctx); if (f) host.append(f); break; }
      case 'annotation': case 'annotation-end': case 'bookmark': case 'bookmark-start': case 'bookmark-end': case 'reference-mark': case 'reference-mark-start': case 'reference-mark-end': case 'change-start': case 'change-end': case 'change': break;
      default: inline(n.children, host, ctx);
    }
  }
}

function renderTable(t: XNode, ctx: OdfCtx): HTMLElement {
  const table = document.createElement('table');
  table.className = `dr-odf-table ${ctx.styles.classes('table', attr(t, 'table:style-name'))}`;
  const cg = document.createElement('colgroup');
  const cols = descendants(t, 'table-column');
  for (const c of cols) {
    const rep = Math.min(512, Number(attr(c, 'table:number-columns-repeated') ?? 1));
    for (let k = 0; k < rep; k++) { const col = document.createElement('col'); col.className = ctx.styles.classes('table-column', attr(c, 'table:style-name')); cg.append(col); }
  }
  table.append(cg);
  const rows = descendants(t, 'table-row');
  for (const r of rows) {
    const rep = Math.min(1000, Number(attr(r, 'table:number-rows-repeated') ?? 1));
    for (let k = 0; k < rep; k++) {
      const tr = document.createElement('tr');
      tr.className = ctx.styles.classes('table-row', attr(r, 'table:style-name'));
      for (const c of kids(r)) {
        if (c.local === 'covered-table-cell') continue;
        if (c.local !== 'table-cell') continue;
        const crep = Math.min(512, Number(attr(c, 'table:number-columns-repeated') ?? 1));
        for (let q = 0; q < crep; q++) {
          const td = document.createElement('td');
          td.className = ctx.styles.classes('table-cell', attr(c, 'table:style-name'));
          const cs = Number(attr(c, 'table:number-columns-spanned') ?? 1), rs = Number(attr(c, 'table:number-rows-spanned') ?? 1);
          if (cs > 1) td.colSpan = cs; if (rs > 1) td.rowSpan = rs;
          renderTextContent(c.children, td, { ...ctx, pageBreak: () => {}, topBody: undefined });
          tr.append(td);
        }
      }
      table.append(tr);
    }
  }
  return table;
}

const ODF_SHAPES: Record<string, string> = {
  rectangle: 'rect', 'round-rectangle': 'roundRect', ellipse: 'ellipse', circle: 'ellipse', 'isosceles-triangle': 'triangle', 'right-triangle': 'rtTriangle',
  diamond: 'diamond', parallelogram: 'parallelogram', trapezoid: 'trapezoid', hexagon: 'hexagon', octagon: 'octagon', pentagon: 'pentagon', 'right-arrow': 'rightArrow',
  'left-arrow': 'leftArrow', 'up-arrow': 'upArrow', 'down-arrow': 'downArrow', 'left-right-arrow': 'leftRightArrow', star5: 'star5', star4: 'star4', star6: 'star6', star8: 'star8', star12: 'star12', star24: 'star24',
  'cross': 'plus', heart: 'heart', 'lightning': 'lightningBolt', sun: 'sun', moon: 'moon', cloud: 'cloud', chevron: 'chevron', 'pentagon-right': 'homePlate', 'flowchart-process': 'rect',
  'flowchart-decision': 'diamond', 'flowchart-terminator': 'flowChartTerminator', 'flowchart-document': 'flowChartDocument', 'flowchart-connector': 'ellipse', 'flowchart-data': 'flowChartInputOutput',
  'flowchart-alternate-process': 'roundRect', 'flowchart-predefined-process': 'flowChartPredefinedProcess', ring: 'donut', 'block-arc': 'blockArc', 'can': 'can', cube: 'cube', frame: 'frame',
};

/** A drawing element (frame / custom-shape / rect / ellipse / line / group). Absolute when it has
 *  svg:x/y (presentations, page-anchored frames); inline otherwise. */
function frame(n: XNode, ctx: OdfCtx, absolute = false): HTMLElement | undefined {
  const x = lengthPx(attr(n, 'svg:x')), y = lengthPx(attr(n, 'svg:y'));
  const w = lengthPx(attr(n, 'svg:width'), 0), h = lengthPx(attr(n, 'svg:height'), 0);
  const e = document.createElement('div');
  e.className = `dr-odf-frame ${ctx.styles.classes('graphic', attr(n, 'draw:style-name'))} ${ctx.styles.classes('presentation', attr(n, 'presentation:style-name'))}`;
  e.style.width = w ? `${w}px` : 'auto';
  e.style.height = h ? `${h}px` : 'auto';
  if (absolute) { e.style.position = 'absolute'; e.style.left = `${x}px`; e.style.top = `${y}px`; }
  else { e.style.display = attr(n, 'text:anchor-type') === 'as-char' ? 'inline-block' : 'block'; e.style.position = 'relative'; }
  const tf = attr(n, 'draw:transform');
  if (tf) {
    // rotate(<rad>) translate(x y) — ODF rotates around the origin, then translates.
    const rot = tf.match(/rotate\s*\(\s*(-?[\d.e-]+)\s*\)/);
    const tr = tf.match(/translate\s*\(\s*(-?[\d.]+[a-z]*)\s+(-?[\d.]+[a-z]*)\s*\)/);
    if (tr && absolute) { e.style.left = `${lengthPx(tr[1])}px`; e.style.top = `${lengthPx(tr[2])}px`; }
    if (rot) { e.style.transformOrigin = '0 0'; e.style.transform = `rotate(${(-parseFloat(rot[1]) * 180) / Math.PI}deg)`; }
  }
  const gs = ctx.styles.get('graphic', attr(n, 'draw:style-name')) ?? ctx.styles.get('presentation', attr(n, 'presentation:style-name'));
  const gp = kid(gs, 'graphic-properties');
  const fillKind = attr(gp, 'draw:fill');
  const fill = fillKind === 'none' ? 'none' : attr(gp, 'draw:fill-color') ?? (n.local === 'frame' ? 'none' : '#729fcf');
  const strokeKind = attr(gp, 'draw:stroke');
  const stroke = strokeKind === 'none' ? undefined : attr(gp, 'svg:stroke-color') ?? (n.local === 'frame' ? undefined : '#3465a4');
  const sw = Math.max(1, lengthPx(attr(gp, 'svg:stroke-width'), 1));
  if (n.local === 'g') {
    for (const c of kids(n)) { const f = frame(c, ctx, true); if (f) e.append(f); }
    e.style.position = absolute ? 'absolute' : 'relative'; e.style.left = '0'; e.style.top = '0'; e.style.width = '100%'; e.style.height = '100%';
    return e;
  }
  if (n.local === 'line') {
    const x1 = lengthPx(attr(n, 'svg:x1')), y1 = lengthPx(attr(n, 'svg:y1')), x2 = lengthPx(attr(n, 'svg:x2')), y2 = lengthPx(attr(n, 'svg:y2'));
    e.style.cssText = 'position:absolute;left:0;top:0;width:0;height:0;overflow:visible';
    e.innerHTML = `<svg style="position:absolute;overflow:visible" width="1" height="1"><line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${stroke ?? '#000'}" stroke-width="${sw}"/></svg>`;
    return e;
  }
  let geom: string | undefined;
  if (n.local === 'custom-shape') {
    const eg = kid(n, 'enhanced-geometry');
    const type = attr(eg, 'draw:type') ?? 'rectangle';
    const preset = ODF_SHAPES[type] ?? (type.startsWith('ooxml-') ? type.slice(6) : undefined);
    const paths = preset ? presetGeometry(preset, w, h) : undefined;
    if (paths) geom = paths.map((p) => p.d).join(' ');
    else {
      const ep = attr(eg, 'draw:enhanced-path');
      const vb = (attr(eg, 'svg:viewBox') ?? `0 0 ${w} ${h}`).split(/\s+/).map(Number);
      if (ep && !/[?$]/.test(ep)) geom = ep.replace(/[NF S]/g, ' ').trim();
      if (geom) { const sx = w / (vb[2] || w), sy = h / (vb[3] || h); e.innerHTML = `<svg width="${w}" height="${h}" style="position:absolute;inset:0;overflow:visible"><path transform="scale(${sx},${sy})" d="${geom.replace(/"/g, '')}" fill="${fill}" stroke="${stroke ?? 'none'}" stroke-width="${sw / Math.max(sx, sy)}"/></svg>`; geom = undefined; }
      else { ctx.warn(`ODF shape type "${type}" approximated`); geom = presetGeometry('rect', w, h)![0].d; }
    }
  } else if (n.local === 'rect') geom = presetGeometry(attr(n, 'draw:corner-radius') ? 'roundRect' : 'rect', w, h)![0].d;
  else if (n.local === 'ellipse' || n.local === 'circle') geom = presetGeometry('ellipse', w, h)![0].d;
  if (n.local !== 'frame') { e.style.background = 'transparent'; e.style.border = '0'; e.style.boxShadow = 'none'; }
  if (geom) e.insertAdjacentHTML('afterbegin', `<svg width="${w}" height="${h}" style="position:absolute;inset:0;overflow:visible" aria-hidden="true"><path d="${geom}" fill="${fill}" stroke="${stroke ?? 'none'}" stroke-width="${sw}"/></svg>`);
  // content: image / text box / text in shape
  const img = kid(n, 'image');
  const href = attr(img, 'xlink:href');
  if (href) {
    const url = /^https?:/.test(href) ? href : ctx.media(href.replace(/^\.\//, ''));
    if (url && !/\.(svm|wmf|emf)$/i.test(href)) { const im = document.createElement('img'); im.src = url; im.alt = textOf(kid(n, 'desc')) || ''; im.style.cssText = 'width:100%;height:100%;object-fit:fill;display:block'; e.append(im); }
    else if (url) ctx.warn(`Image ${href} is a vector metafile (SVM/WMF/EMF) browsers cannot draw`);
  }
  const obj = kid(n, 'object');
  if (obj && !href) {
    const repl = kid(n, 'image');
    if (!repl) ctx.warn('Embedded object (chart/OLE) without a replacement image');
  }
  const tb = kid(n, 'text-box');
  const textHost = document.createElement('div');
  textHost.className = 'dr-odf-text';
  if (tb) renderTextContent(tb.children, textHost, { ...ctx, pageBreak: () => {}, topBody: undefined });
  else if (n.local !== 'frame') renderTextContent(kids(n).filter((k) => k.local === 'p' || k.local === 'list'), textHost, { ...ctx, pageBreak: () => {}, topBody: undefined });
  if (textHost.childNodes.length) {
    const va = attr(gp, 'draw:textarea-vertical-align');
    textHost.style.cssText = `position:${absolute || h ? 'absolute' : 'relative'};inset:0;display:flex;flex-direction:column;justify-content:${va === 'middle' ? 'center' : va === 'bottom' ? 'flex-end' : 'flex-start'};padding:${lengthPx(attr(gp, 'fo:padding-top'), 4)}px ${lengthPx(attr(gp, 'fo:padding-right'), 6)}px ${lengthPx(attr(gp, 'fo:padding-bottom'), 4)}px ${lengthPx(attr(gp, 'fo:padding-left'), 6)}px;`;
    if (!tb && n.local !== 'frame') textHost.style.textAlign = 'center';
    e.append(textHost);
  }
  return e;
}

function openOdf(bytes: Uint8Array) {
  const zip = new ZipArchive(bytes);
  const content = zip.text('content.xml');
  if (!content) throw new Error('content.xml missing (flat .fodt files are not supported yet)');
  const pool = new UrlPool();
  const urls = new Map<string, string>();
  const media = (p: string) => { if (urls.has(p)) return urls.get(p); const b = zip.blob(p, mimeFromName(p)); const u = b ? pool.create(b) : undefined; if (u) urls.set(p, u); return u; };
  const c = root(parseXml(content, { keepWhitespace: true }));
  const s = zip.has('styles.xml') ? root(parseXml(zip.text('styles.xml')!, { keepWhitespace: true })) : undefined;
  const metaXml = zip.has('meta.xml') ? root(parseXml(zip.text('meta.xml')!)) : undefined;
  const meta: Record<string, string> = {};
  for (const m of kids(kid(metaXml, 'meta'))) { const t = textOf(m).trim(); if (t && m.local !== 'document-statistic') meta[m.local] = t; }
  const styles = new OdfStyles([s, c], media);
  return { zip, c, s, styles, media, pool, meta };
}

export const odtAdapter: RenderAdapter = {
  id: 'docrender-odt',
  name: 'docrender OpenDocument Text renderer',
  formats: ['odt'],
  fidelity: 'high',
  priority: 10,
  async render(ctx): Promise<AdapterDocument> {
    const { c, s, styles, media, pool, meta } = openOdf(await ctx.source.bytes());
    // page layout from the default master page
    const master = kids(kid(s, 'master-styles'), 'master-page')[0];
    const layout = styles.get('page-layout', attr(master, 'style:page-layout-name'));
    const lp = kid(layout, 'page-layout-properties');
    const pw = lengthPx(attr(lp, 'fo:page-width'), 816), ph = lengthPx(attr(lp, 'fo:page-height'), 1056);
    const mt = lengthPx(attr(lp, 'fo:margin-top'), 96), mr = lengthPx(attr(lp, 'fo:margin-right'), 96), mb = lengthPx(attr(lp, 'fo:margin-bottom'), 96), ml = lengthPx(attr(lp, 'fo:margin-left'), 96);
    const rootEl = ctx.container;
    rootEl.classList.add('dr-paged');
    const list = el('div', { class: `dr-pages ${styles.scope}` });
    const sheet = styles.styleSheet();
    rootEl.append(sheet, list);
    const pages: HTMLElement[] = [];
    const notes: HTMLElement[] = [];
    const headerEl = kid(master, 'header'), footerEl = kid(master, 'footer');
    const newPage = () => {
      const p = el('div', { class: 'dr-page dr-odt-page', 'data-page-index': pages.length, style: `width:${pw}px;min-height:${ph}px;padding:${mt}px ${mr}px ${mb}px ${ml}px` });
      const body = el('div', { class: 'dr-odt-body' });
      body.dataset.odfTop = '1';
      p.append(body);
      list.append(p); pages.push(p);
      return body;
    };
    let body = newPage();
    let pageHasContent = false;
    const octx: OdfCtx = {
      styles, media, notes, warn: (m) => ctx.warn(m),
      pageBreak: () => { if (pageHasContent) { body = newPage(); pageHasContent = false; } },
      topBody: () => { pageHasContent = true; return body; },
    };
    renderTextContent(kid(kid(c, 'body'), 'text')?.children ?? [], body, octx);
    if (!pageHasContent && pages.length > 1) { pages.pop()!.remove(); }
    // header/footer on every page
    for (const p of pages) {
      if (headerEl) { const hd = el('div', { class: 'dr-odt-header' }); renderTextContent(headerEl.children, hd, { ...octx, pageBreak: () => {}, topBody: undefined }); p.prepend(hd); }
      if (footerEl) { const ft = el('div', { class: 'dr-odt-footer' }); renderTextContent(footerEl.children, ft, { ...octx, pageBreak: () => {}, topBody: undefined }); p.append(ft); }
    }
    if (notes.length) { const nb = el('div', { class: 'dr-odf-notes' }); nb.append(...notes); pages[pages.length - 1].append(nb); }
    styles.refresh(sheet);
    const tracker = new PageTracker(rootEl, () => pages);
    const heads = Array.from(list.querySelectorAll<HTMLElement>('h1,h2,h3'));
    return {
      pageCount: pages.length,
      outline: heads.map((h) => ({ title: h.textContent ?? '', page: Number(h.closest('[data-page-index]')?.getAttribute('data-page-index') ?? 0) })).filter((o) => o.title.trim()),
      metadata: meta,
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      contentWidth: () => pw + 32,
      destroy() { tracker.destroy(); pool.revokeAll(); list.remove(); sheet.remove(); },
    };
  },
};

export const odpAdapter: RenderAdapter = {
  id: 'docrender-odp',
  name: 'docrender OpenDocument Presentation renderer',
  formats: ['odp'],
  fidelity: 'high',
  priority: 10,
  async render(ctx): Promise<AdapterDocument> {
    const { c, s, styles, media, pool, meta } = openOdf(await ctx.source.bytes());
    const pres = kid(kid(c, 'body'), 'presentation');
    const slides = kids(pres, 'page');
    if (!slides.length) throw new Error('Presentation has no pages');
    const masters = new Map(kids(kid(s, 'master-styles'), 'master-page').map((m) => [attr(m, 'style:name')!, m] as const));
    const firstMaster = masters.get(attr(slides[0], 'draw:master-page-name') ?? '') ?? [...masters.values()][0];
    const lp = kid(styles.get('page-layout', attr(firstMaster, 'style:page-layout-name')), 'page-layout-properties');
    const W = lengthPx(attr(lp, 'fo:page-width'), 1056), H = lengthPx(attr(lp, 'fo:page-height'), 594);
    const rootEl = ctx.container;
    rootEl.classList.add('dr-paged', 'dr-slides');
    const list = el('div', { class: `dr-pages dr-slide-list ${styles.scope}` });
    const sheet = styles.styleSheet();
    rootEl.append(sheet, list);
    const octx: OdfCtx = { styles, media, notes: [], warn: (m) => ctx.warn(m), pageBreak: () => {} };
    const bgOf = (styleName: string | undefined) => { const st = styles.get('drawing-page', styleName); const gp = kid(st, 'drawing-page-properties'); if (!gp) return undefined; if (attr(gp, 'draw:fill') === 'solid' && attr(gp, 'draw:fill-color')) return attr(gp, 'draw:fill-color'); if (attr(gp, 'draw:fill') === 'bitmap') { const img = styles.get('fill-image', attr(gp, 'draw:fill-image-name')); const href = attr(img, 'xlink:href'); const u = href ? media(href) : undefined; return u ? `url("${u}") center/cover` : undefined; } return undefined; };
    let zoom = Math.min(1.5, Math.max(0.2, ((rootEl.clientWidth || W + 48) - 48) / W));
    const frames: { f: HTMLElement; holder: HTMLElement; page: XNode; rendered: boolean }[] = slides.map((page, i) => {
      const f = el('div', { class: 'dr-page dr-slide-frame', 'data-page-index': i, role: 'region', 'aria-label': `Slide ${i + 1}` });
      const holder = el('div', { class: 'dr-slide-holder', style: `width:${W * zoom}px;height:${H * zoom}px` });
      f.append(holder); list.append(f);
      return { f, holder, page, rendered: false };
    });
    const renderPage = (page: XNode) => {
      const master = masters.get(attr(page, 'draw:master-page-name') ?? '') ?? firstMaster;
      const slide = el('div', { class: 'dr-slide', style: `width:${W}px;height:${H}px;background:${bgOf(attr(page, 'draw:style-name')) ?? bgOf(attr(master, 'draw:style-name')) ?? '#fff'};transform:scale(${zoom})` });
      for (const n of kids(master)) { if (attr(n, 'presentation:placeholder') === 'true' || n.local === 'notes') continue; if (attr(n, 'presentation:class') && ['title', 'outline', 'subtitle', 'notes', 'page-number', 'date-time', 'footer', 'header'].includes(attr(n, 'presentation:class')!)) continue; const e = frame(n, octx, true); if (e) slide.append(e); }
      for (const n of kids(page)) { if (n.local === 'notes' || n.local === 'forms' || n.local === 'animations') continue; const e = frame(n, octx, true); if (e) slide.append(e); }
      styles.refresh(sheet);
      return slide;
    };
    const lazy = new LazyMount(rootEl, (e) => { const fr = frames.find((x) => x.f === e); if (fr && !fr.rendered) { fr.rendered = true; fr.holder.append(renderPage(fr.page)); } }, undefined, 1600);
    frames.forEach((fr) => lazy.observe(fr.f));
    const tracker = new PageTracker(rootEl, () => frames.map((x) => x.f));
    const titles = slides.map((p, i) => { const t = descendants(p, 'frame').find((f) => attr(f, 'presentation:class') === 'title'); return (t ? descendants(t, 'p').map(textOf).join(' ').trim() : '') || attr(p, 'draw:name') || `Slide ${i + 1}`; });
    return {
      pageCount: slides.length,
      pageUnit: 'slide',
      pageLabels: titles,
      outline: titles.map((title, page) => ({ title, page })),
      metadata: { ...meta, slideSize: { w: W, h: H } },
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      setZoom: (z) => { const keep = tracker.page; zoom = z * Math.min(1.5, Math.max(0.2, ((rootEl.clientWidth || W + 48) - 48) / W)); for (const fr of frames) { fr.holder.style.width = `${W * zoom}px`; fr.holder.style.height = `${H * zoom}px`; const sl = fr.holder.firstElementChild as HTMLElement | null; if (sl) sl.style.transform = `scale(${zoom})`; } tracker.goTo(keep); },
      contentWidth: () => W + 48,
      getText: async () => slides.map((p, i) => `--- Slide ${i + 1} ---\n${descendants(p, 'p').map(textOf).join('\n')}`).join('\n\n'),
      destroy() { lazy.destroy(); tracker.destroy(); pool.revokeAll(); list.remove(); sheet.remove(); },
    };
  },
};
