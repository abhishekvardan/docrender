// DrawingML shape tree renderer (used by PresentationML slides and SmartArt drawings).
// Shapes → absolutely positioned elements: SVG for geometry/fill/line/picture, HTML for text
// (selectable, searchable, real font shaping). Inheritance (placeholders, list styles) is
// supplied by the host through `DrawCtx`.
import { kid, kids, attr, num, path, textOf, descendants, parseXml, root, type XNode } from '../../core/xml';
import { resolveColor, css, type ResolvedColor, type Theme } from './color';
import { geometryFor, type GeomPath } from './geometry';
import { cssFont } from './fonts';
import { parseChart, renderChartSvg } from './chart';
import { builtinTableStyle } from './table-styles';

export const EMU_PX = 9525;
const px = (emu: number | undefined) => (emu ?? 0) / EMU_PX;
const PT = 96 / 72;

export interface Rel { target: string; type: string; external: boolean }
export type Rels = Record<string, Rel>;

/** Inherited text/shape properties for one shape (placeholder chain resolved by the host). */
export interface Inherited {
  /** spPr nodes, nearest first (shape, layout placeholder, master placeholder). */
  spPr: XNode[];
  /** bodyPr nodes, nearest first. */
  bodyPr: XNode[];
  /** list-style nodes (a:lstStyle or p:titleStyle/bodyStyle/otherStyle), nearest first. */
  lstStyles: XNode[];
  /** Shape style (p:style) for fontRef colour etc. */
  style?: XNode;
}

export interface DrawCtx {
  theme: Theme;
  clrMap: Record<string, string>;
  rels: Rels;
  partPath: string;
  media(target: string): string | undefined;
  readText(target: string): string | undefined;
  readRels(target: string): Rels;
  inherit(sp: XNode): Inherited;
  warn(msg: string): void;
  uid(): string;
  slideNumber?: number;
  tableStyles?: XNode;
  /** Group fill for grpFill children. */
  groupFill?: XNode;
}

// ---- colour/fill helpers ------------------------------------------------------------------

export function color(n: XNode | undefined, ctx: DrawCtx, ph?: ResolvedColor): ResolvedColor | undefined {
  return resolveColor(n, ctx.theme, { map: ctx.clrMap, phClr: ph });
}

interface Paint { fill: string; defs: string; opacity?: number }

const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];

export function findFill(nodes: (XNode | undefined)[]): XNode | undefined {
  for (const n of nodes) { if (!n) continue; const f = kids(n).find((k) => FILLS.includes(k.local)); if (f) return f; }
  return undefined;
}

/** A fill element → SVG paint (+ defs). */
export function svgPaint(fill: XNode | undefined, ctx: DrawCtx, w: number, h: number, ph?: ResolvedColor, partRels?: Rels): Paint | undefined {
  if (!fill) return undefined;
  switch (fill.local) {
    case 'noFill': return { fill: 'none', defs: '' };
    case 'solidFill': { const c = color(fill, ctx, ph); return c ? { fill: `#${c.hex}`, opacity: c.alpha, defs: '' } : undefined; }
    case 'grpFill': return ctx.groupFill ? svgPaint(ctx.groupFill, ctx, w, h, ph) : undefined;
    case 'gradFill': {
      const id = ctx.uid();
      const stops = kids(kid(fill, 'gsLst'), 'gs').map((gs) => ({ pos: Number(attr(gs, 'pos') ?? 0) / 1000, c: color(gs, ctx, ph) })).sort((a, b) => a.pos - b.pos);
      const st = stops.map((s) => `<stop offset="${s.pos}%" stop-color="#${s.c?.hex ?? '000000'}" stop-opacity="${s.c?.alpha ?? 1}"/>`).join('');
      const pth = kid(fill, 'path');
      if (pth) {
        const r = kid(pth, 'fillToRect');
        const cx = 50 + (Number(attr(r, 'l') ?? 50000) - Number(attr(r, 'r') ?? 50000)) / 2000, cy = 50 + (Number(attr(r, 't') ?? 50000) - Number(attr(r, 'b') ?? 50000)) / 2000;
        return { fill: `url(#${id})`, defs: `<radialGradient id="${id}" cx="${cx}%" cy="${cy}%" r="${attr(pth, 'path') === 'rect' ? 75 : 71}%">${st}</radialGradient>` };
      }
      const angDeg = Number(attr(kid(fill, 'lin'), 'ang') ?? 0) / 60000;
      const a = (angDeg * Math.PI) / 180;
      // Direction vector in the shape box (scaled gradients follow the box aspect).
      const dx = Math.cos(a), dy = Math.sin(a);
      const x1 = 50 - dx * 50, y1 = 50 - dy * 50, x2 = 50 + dx * 50, y2 = 50 + dy * 50;
      return { fill: `url(#${id})`, defs: `<linearGradient id="${id}" x1="${x1}%" y1="${y1}%" x2="${x2}%" y2="${y2}%">${st}</linearGradient>` };
    }
    case 'blipFill': {
      const rid = attr(kid(fill, 'blip'), 'r:embed') ?? attr(kid(fill, 'blip'), 'embed');
      const rel = rid ? (partRels ?? ctx.rels)[rid] : undefined;
      const url = rel ? ctx.media(rel.target) : undefined;
      if (!url) return undefined;
      const id = ctx.uid();
      const tile = kid(fill, 'tile');
      if (tile) return { fill: `url(#${id})`, defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${Math.max(8, w / 4)}" height="${Math.max(8, h / 4)}"><image href="${url}" width="${Math.max(8, w / 4)}" height="${Math.max(8, h / 4)}" preserveAspectRatio="none"/></pattern>` };
      return { fill: `url(#${id})`, defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${w}" height="${h}"><image href="${url}" width="${w}" height="${h}" preserveAspectRatio="none"/></pattern>` };
    }
    case 'pattFill': {
      const fg = color(kid(fill, 'fgClr'), ctx, ph), bg = color(kid(fill, 'bgClr'), ctx, ph);
      const id = ctx.uid();
      return { fill: `url(#${id})`, defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" width="8" height="8"><rect width="8" height="8" fill="#${bg?.hex ?? 'FFFFFF'}"/><path d="M0,8L8,0M-2,2L2,-2M6,10L10,6" stroke="#${fg?.hex ?? '000000'}" stroke-width="1"/></pattern>` };
    }
  }
  return undefined;
}

/** CSS background for slide backgrounds / table cells. */
export function cssPaint(fill: XNode | undefined, ctx: DrawCtx, ph?: ResolvedColor): string | undefined {
  if (!fill) return undefined;
  if (fill.local === 'solidFill') return css(color(fill, ctx, ph));
  if (fill.local === 'noFill') return 'transparent';
  if (fill.local === 'gradFill') {
    const stops = kids(kid(fill, 'gsLst'), 'gs').map((gs) => ({ pos: Number(attr(gs, 'pos') ?? 0) / 1000, c: css(color(gs, ctx, ph)) })).sort((a, b) => a.pos - b.pos);
    const list = stops.map((s) => `${s.c} ${s.pos}%`).join(', ');
    if (kid(fill, 'path')) return `radial-gradient(circle at center, ${list})`;
    const ang = Number(attr(kid(fill, 'lin'), 'ang') ?? 0) / 60000;
    return `linear-gradient(${ang + 90}deg, ${list})`;
  }
  if (fill.local === 'blipFill') {
    const rid = attr(kid(fill, 'blip'), 'r:embed');
    const rel = rid ? ctx.rels[rid] : undefined;
    const url = rel ? ctx.media(rel.target) : undefined;
    return url ? `url("${url}") center / ${kid(fill, 'tile') ? 'auto' : '100% 100%'} ${kid(fill, 'tile') ? 'repeat' : 'no-repeat'}` : undefined;
  }
  if (fill.local === 'pattFill') return css(color(kid(fill, 'fgClr'), ctx, ph));
  return undefined;
}

// ---- line ----------------------------------------------------------------------------------

interface Stroke { color: string; opacity: number; width: number; dash?: string; cap: string; join: string; head?: string; tail?: string; compound?: string }

const DASH: Record<string, number[]> = { dash: [4, 3], dashDot: [4, 3, 1, 3], dot: [1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1] };

function strokeOf(ln: XNode | undefined, lnRef: XNode | undefined, ctx: DrawCtx): Stroke | undefined {
  let line = ln;
  let ph: ResolvedColor | undefined;
  if (lnRef) {
    ph = color(lnRef, ctx);
    const idx = Number(attr(lnRef, 'idx') ?? 0);
    const themeLn = idx > 0 ? ctx.theme.lineStyles[idx - 1] : undefined;
    // Explicit ln properties override the referenced theme line.
    if (!line) line = themeLn;
    else if (themeLn && !kids(line).some((k) => FILLS.includes(k.local))) line = { ...line, children: [...line.children, ...kids(themeLn).filter((k) => FILLS.includes(k.local))] };
    if (line && attr(line, 'w') === undefined && themeLn && attr(themeLn, 'w')) line = { ...line, attrs: { ...line.attrs, w: attr(themeLn, 'w')! } };
  }
  if (!line) return undefined;
  const f = kids(line).find((k) => FILLS.includes(k.local));
  if (!f || f.local === 'noFill') return undefined;
  let c: ResolvedColor | undefined;
  if (f.local === 'solidFill') c = color(f, ctx, ph);
  else if (f.local === 'gradFill') c = color(descendants(f, 'gs')[0], ctx, ph);
  if (!c) return undefined;
  const width = Math.max(0.5, px(Number(attr(line, 'w') ?? 9525)));
  const pd = attr(kid(line, 'prstDash'), 'val');
  const end = (n: XNode | undefined) => { const t = attr(n, 'type'); return t && t !== 'none' ? t : undefined; };
  return {
    color: `#${c.hex}`, opacity: c.alpha, width,
    dash: pd && DASH[pd] ? DASH[pd].map((d) => d * width).join(' ') : undefined,
    cap: attr(line, 'cap') === 'rnd' ? 'round' : attr(line, 'cap') === 'sq' ? 'square' : 'butt',
    join: kid(line, 'round') ? 'round' : kid(line, 'bevel') ? 'bevel' : 'miter',
    head: end(kid(line, 'headEnd')), tail: end(kid(line, 'tailEnd')),
  };
}

function marker(id: string, type: string, color: string, w: number, start: boolean) {
  const s = Math.max(3, w * 3);
  const shape = type === 'oval' ? `<circle cx="5" cy="5" r="4" fill="${color}"/>` : type === 'diamond' ? `<path d="M5,0L10,5L5,10L0,5Z" fill="${color}"/>` : type === 'arrow' ? `<path d="M0,0L10,5L0,10" fill="none" stroke="${color}" stroke-width="1.5"/>` : `<path d="M0,0L10,5L0,10Z" fill="${color}"/>`;
  return `<marker id="${id}" viewBox="0 0 10 10" refX="${type === 'oval' || type === 'diamond' ? 5 : 9}" refY="5" markerWidth="${s / w}" markerHeight="${s / w}" orient="${start ? 'auto-start-reverse' : 'auto'}" markerUnits="strokeWidth">${shape}</marker>`;
}

// ---- transforms ----------------------------------------------------------------------------

export interface Box { x: number; y: number; w: number; h: number; rot: number; flipH: boolean; flipV: boolean }

export function xfrmBox(x: XNode | undefined): Box | undefined {
  if (!x) return undefined;
  const off = kid(x, 'off'), ext = kid(x, 'ext');
  if (!off && !ext) return undefined;
  return {
    x: px(num(off, 'x', 0)), y: px(num(off, 'y', 0)), w: px(num(ext, 'cx', 0)), h: px(num(ext, 'cy', 0)),
    rot: Number(attr(x, 'rot') ?? 0) / 60000, flipH: attr(x, 'flipH') === '1', flipV: attr(x, 'flipV') === '1',
  };
}

/** Child coordinate space of a group → parent space. */
export interface Space { ox: number; oy: number; sx: number; sy: number; cx: number; cy: number }
export const IDENTITY: Space = { ox: 0, oy: 0, sx: 1, sy: 1, cx: 0, cy: 0 };
const mapBox = (b: Box, s: Space): Box => ({ ...b, x: s.ox + (b.x - s.cx) * s.sx, y: s.oy + (b.y - s.cy) * s.sy, w: b.w * s.sx, h: b.h * s.sy });

// ---- text ----------------------------------------------------------------------------------

function lvlProps(stacks: XNode[], lvl: number): XNode[] {
  const out: XNode[] = [];
  for (const s of stacks) { const p = kid(s, `lvl${lvl + 1}pPr`); if (p) out.push(p); }
  for (const s of stacks) { const p = kid(s, 'defPPr'); if (p) out.push(p); }
  return out;
}
function firstAttr(nodes: (XNode | undefined)[], name: string): string | undefined { for (const n of nodes) { const v = attr(n, name); if (v !== undefined) return v; } return undefined; }
function firstKid(nodes: (XNode | undefined)[], local: string): XNode | undefined { for (const n of nodes) { const v = kid(n, local); if (v) return v; } return undefined; }

const AUTONUM: Record<string, (n: number) => string> = {
  arabicPeriod: (n) => `${n}.`, arabicParenR: (n) => `${n})`, arabicParenBoth: (n) => `(${n})`, arabicPlain: (n) => `${n}`,
  romanUcPeriod: (n) => `${roman(n)}.`, romanLcPeriod: (n) => `${roman(n).toLowerCase()}.`, romanUcParenR: (n) => `${roman(n)})`, romanLcParenR: (n) => `${roman(n).toLowerCase()})`,
  alphaUcPeriod: (n) => `${alpha(n)}.`, alphaLcPeriod: (n) => `${alpha(n).toLowerCase()}.`, alphaUcParenR: (n) => `${alpha(n)})`, alphaLcParenR: (n) => `${alpha(n).toLowerCase()})`, alphaLcParenBoth: (n) => `(${alpha(n).toLowerCase()})`,
};
function roman(n: number) { const m: [number, string][] = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]; let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; }
function alpha(n: number) { let s = ''; while (n > 0) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return s; }

function fontFace(typeface: string | undefined, ctx: DrawCtx): string | undefined {
  if (!typeface) return undefined;
  if (typeface === '+mj-lt') return ctx.theme.majorFont;
  if (typeface === '+mn-lt') return ctx.theme.minorFont;
  if (typeface === '+mj-ea') return ctx.theme.majorEa || ctx.theme.majorFont;
  if (typeface === '+mn-ea') return ctx.theme.minorEa || ctx.theme.minorFont;
  if (typeface.startsWith('+')) return ctx.theme.minorFont;
  return typeface;
}

export interface TextOpts { fontScale: number; lnSpcReduction: number; fontRefColor?: ResolvedColor; defaultColor?: string; tableText?: { color?: string; bold?: boolean } }

/** Render a:txBody paragraphs into `host`. */
export function renderParagraphs(host: HTMLElement, txBody: XNode, inh: XNode[], ctx: DrawCtx, o: TextOpts) {
  const counters: number[] = [];
  let paraIndex = 0;
  for (const p of kids(txBody, 'p')) {
    const pPr = kid(p, 'pPr');
    const lvl = Number(attr(pPr, 'lvl') ?? 0);
    const lp = lvlProps(inh, lvl);
    const chain = [pPr, ...lp];
    const pe = document.createElement('p');
    pe.className = 'dr-p';
    pe.dataset.para = String(paraIndex++);
    const algn = firstAttr(chain, 'algn') ?? 'l';
    pe.style.textAlign = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' || algn === 'dist' ? 'justify' : 'left';
    const marL = px(Number(firstAttr(chain, 'marL') ?? 0));
    const indent = px(Number(firstAttr(chain, 'indent') ?? 0));
    pe.style.paddingLeft = `${marL}px`;
    pe.style.textIndent = `${indent}px`;
    const rtl = firstAttr(chain, 'rtl') === '1';
    if (rtl) pe.dir = 'rtl';
    // spacing
    const sp = (local: string) => { const s = firstKid(chain, local); const pct = kid(s, 'spcPct'), pts = kid(s, 'spcPts'); return { pct: pct ? Number(attr(pct, 'val')) / 100000 : undefined, pts: pts ? Number(attr(pts, 'val')) / 100 : undefined }; };
    const ln = sp('lnSpc'), bef = sp('spcBef'), aft = sp('spcAft');
    // Run defaults for size (used by percentage spacing)
    const defR = [kid(pPr, 'defRPr'), ...lp.map((x) => kid(x, 'defRPr'))];
    const firstRun = kids(p).find((k) => k.local === 'r' || k.local === 'fld');
    const sizePt = (Number(firstAttr([kid(firstRun, 'rPr'), ...defR, kid(p, 'endParaRPr')], 'sz') ?? 1800) / 100) * o.fontScale;
    const lineFactor = (ln.pct ?? 1) * (1 - o.lnSpcReduction);
    if (ln.pts !== undefined) pe.style.lineHeight = `${ln.pts * PT * (1 - o.lnSpcReduction)}px`;
    else pe.style.lineHeight = String(1.2 * lineFactor);
    if (bef.pts !== undefined) pe.style.marginTop = `${bef.pts * PT}px`; else if (bef.pct !== undefined) pe.style.marginTop = `${bef.pct * sizePt * PT * 1.2}px`;
    if (aft.pts !== undefined) pe.style.marginBottom = `${aft.pts * PT}px`; else if (aft.pct !== undefined) pe.style.marginBottom = `${aft.pct * sizePt * PT * 1.2}px`;

    const runs = kids(p).filter((k) => k.local === 'r' || k.local === 'br' || k.local === 'fld' || k.local === 'm' || k.local === 'AlternateContent');
    const hasText = runs.some((r) => r.local !== 'br' && textOf(kid(r, 't')).length);
    // bullets
    counters.length = Math.max(counters.length, lvl + 1);
    for (let k = lvl + 1; k < counters.length; k++) counters[k] = 0;
    // precedence: the nearest node that defines any bullet element wins
    let bullet: string | undefined;
    for (const n of chain) {
      if (!n) continue;
      if (kid(n, 'buNone')) break;
      if (kid(n, 'buChar')) { bullet = attr(kid(n, 'buChar'), 'char'); break; }
      if (kid(n, 'buAutoNum')) { const a = kid(n, 'buAutoNum')!; counters[lvl] = (counters[lvl] || Number(attr(a, 'startAt') ?? 1) - 1) + 1; bullet = (AUTONUM[attr(a, 'type') ?? 'arabicPeriod'] ?? AUTONUM.arabicPeriod)(counters[lvl]); break; }
      if (kid(n, 'buBlip')) { bullet = '•'; break; }
    }
    if (!buAutoNumIn(chain)) counters[lvl] = 0;
    if (bullet && hasText) {
      const b = document.createElement('span');
      b.className = 'dr-bullet';
      b.setAttribute('aria-hidden', 'true');
      b.textContent = bullet;
      const buFont = attr(firstKid(chain, 'buFont'), 'typeface');
      if (buFont && !/^\+/.test(buFont)) b.style.fontFamily = cssFont(buFont === 'Wingdings' || buFont === 'Symbol' ? 'Arial' : buFont);
      const buClr = firstKid(chain, 'buClr');
      const bc = buClr ? css(color(buClr, ctx)) : undefined;
      if (bc) b.style.color = bc;
      const szPct = attr(firstKid(chain, 'buSzPct'), 'val');
      if (szPct) b.style.fontSize = `${Number(szPct) / 1000}%`;
      // Hanging indent: the bullet occupies the negative indent.
      b.style.display = 'inline-block';
      b.style.minWidth = `${Math.max(0, -indent)}px`;
      b.style.textIndent = '0';
      if (/[-]/.test(bullet)) b.textContent = '•'; // private-use (Wingdings/Symbol) glyphs
      pe.append(b);
    }
    if (!runs.length || !hasText) {
      // Empty paragraph keeps its line height.
      const sz = (Number(firstAttr([kid(p, 'endParaRPr'), ...defR], 'sz') ?? 1800) / 100) * o.fontScale;
      pe.style.fontSize = `${sz * PT}px`;
      pe.append(document.createElement('br'));
      host.append(pe);
      continue;
    }
    for (const r of runs) {
      if (r.local === 'br') { pe.append(document.createElement('br')); continue; }
      if (r.local === 'm' || r.local === 'AlternateContent') { const t = descendants(r, 't').map(textOf).join(''); if (t) pe.append(t); continue; }
      const rPr = kid(r, 'rPr');
      const rc = [rPr, ...defR];
      let text = textOf(kid(r, 't'));
      if (r.local === 'fld' && attr(r, 'type') === 'slidenum' && ctx.slideNumber !== undefined) text = String(ctx.slideNumber);
      const span = document.createElement('span');
      const sz = (Number(firstAttr(rc, 'sz') ?? 1800) / 100) * o.fontScale;
      let s = `font-size:${(sz * PT).toFixed(2)}px;`;
      const latin = fontFace(attr(firstKid(rc, 'latin'), 'typeface'), ctx) ?? (o.tableText ? ctx.theme.minorFont : undefined);
      const ea = fontFace(attr(firstKid(rc, 'ea'), 'typeface'), ctx);
      if (latin || ea) s += `font-family:${cssFont(latin ?? ea)}${ea && latin && ea !== latin ? `, ${cssFont(ea)}` : ''};`;
      const b = firstAttr(rc, 'b'); if (b === '1' || b === 'true' || (b === undefined && o.tableText?.bold)) s += 'font-weight:700;';
      const it = firstAttr(rc, 'i'); if (it === '1' || it === 'true') s += 'font-style:italic;';
      const u = firstAttr(rc, 'u'); const strike = firstAttr(rc, 'strike');
      const deco = [u && u !== 'none' ? 'underline' : '', strike && strike !== 'noStrike' ? 'line-through' : ''].filter(Boolean).join(' ');
      if (deco) s += `text-decoration:${deco};${u === 'dbl' ? 'text-decoration-style:double;' : u?.startsWith('dotted') ? 'text-decoration-style:dotted;' : u?.startsWith('dash') ? 'text-decoration-style:dashed;' : u === 'wavy' ? 'text-decoration-style:wavy;' : ''}`;
      const cap = firstAttr(rc, 'cap'); if (cap === 'all') s += 'text-transform:uppercase;'; else if (cap === 'small') s += 'font-variant:small-caps;';
      const spc = firstAttr(rc, 'spc'); if (spc) s += `letter-spacing:${(Number(spc) / 100) * PT}px;`;
      const base = Number(firstAttr(rc, 'baseline') ?? 0); if (base) s += `vertical-align:${base > 0 ? 'super' : 'sub'};font-size:${(sz * PT * 0.66).toFixed(2)}px;`;
      const fillN = firstKid(rc, 'solidFill') ?? firstKid(rc, 'gradFill');
      const fc = fillN ? css(color(fillN.local === 'gradFill' ? descendants(fillN, 'gs')[0] : fillN, ctx)) : o.tableText?.color ?? (o.fontRefColor ? css(o.fontRefColor) : undefined) ?? o.defaultColor;
      if (fc) s += `color:${fc};`;
      const hl = kid(rPr, 'highlight'); if (hl) { const hc = css(color(hl, ctx)); if (hc) s += `background:${hc};`; }
      if (firstKid(rc, 'effectLst') && kid(firstKid(rc, 'effectLst'), 'outerShdw')) s += 'text-shadow:1px 1px 2px rgba(0,0,0,.4);';
      span.style.cssText = s;
      span.textContent = text;
      const link = kid(rPr, 'hlinkClick');
      const rid = attr(link, 'r:id');
      const rel = rid ? ctx.rels[rid] : undefined;
      if (rel?.external) { const a = document.createElement('a'); a.href = rel.target; a.target = '_blank'; a.rel = 'noopener noreferrer'; a.append(span); pe.append(a); }
      else pe.append(span);
    }
    // paragraph font size for bullets/line metrics
    pe.style.fontSize = `${(sizePt * PT).toFixed(2)}px`;
    host.append(pe);
  }
}

function buAutoNumIn(chain: (XNode | undefined)[]) {
  for (const n of chain) { if (!n) continue; if (kid(n, 'buNone') || kid(n, 'buChar')) return false; if (kid(n, 'buAutoNum')) return true; }
  return false;
}

function textBody(sp: XNode, box: { w: number; h: number }, ctx: DrawCtx, inh: Inherited, extra?: Partial<TextOpts>): HTMLElement | undefined {
  const tx = kid(sp, 'txBody');
  if (!tx || !kids(tx, 'p').some((p) => descendants(p, 't').some((t) => textOf(t).length) || kids(p, 'fld').length)) return undefined;
  const bp = [kid(tx, 'bodyPr'), ...inh.bodyPr];
  const ins = (k: string, d: number) => px(Number(firstAttr(bp, k) ?? d));
  const el = document.createElement('div');
  el.className = 'dr-tx';
  const anchor = firstAttr(bp, 'anchor') ?? 't';
  const vert = firstAttr(bp, 'vert') ?? 'horz';
  el.style.cssText = `position:absolute;inset:0;padding:${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px;display:flex;flex-direction:column;justify-content:${anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start'};`;
  if (firstAttr(bp, 'wrap') === 'none') el.style.whiteSpace = 'nowrap';
  if (vert === 'vert' || vert === 'eaVert' || vert === 'wordArtVert') el.style.writingMode = 'vertical-rl';
  else if (vert === 'vert270') { el.style.writingMode = 'vertical-rl'; el.style.transform = 'rotate(180deg)'; }
  const autofit = firstKid(bp, 'normAutofit');
  const fontScale = autofit ? Number(attr(autofit, 'fontScale') ?? 100000) / 100000 : 1;
  const lnSpcReduction = autofit ? Number(attr(autofit, 'lnSpcReduction') ?? 0) / 100000 : 0;
  const fontRef = kid(inh.style, 'fontRef');
  const lst = [kid(tx, 'lstStyle'), ...inh.lstStyles].filter(Boolean) as XNode[];
  renderParagraphs(el, tx, lst, ctx, { fontScale, lnSpcReduction, fontRefColor: fontRef ? color(fontRef, ctx) : undefined, defaultColor: css(color({ name: 'a:schemeClr', local: 'schemeClr', attrs: { val: 'tx1' }, children: [] }, ctx)), ...extra });
  void box;
  return el;
}

// ---- shapes --------------------------------------------------------------------------------

function cNvPr(n: XNode): XNode | undefined {
  const nv = kids(n).find((k) => k.local.startsWith('nv'));
  return kid(nv, 'cNvPr');
}

function place(el: HTMLElement, b: Box, z?: number) {
  el.style.left = `${b.x}px`; el.style.top = `${b.y}px`; el.style.width = `${b.w}px`; el.style.height = `${b.h}px`;
  if (b.rot) el.style.transform = `rotate(${b.rot}deg)`;
  if (z !== undefined) el.style.zIndex = String(z);
}

function svgShape(paths: GeomPath[], w: number, h: number, paint: Paint | undefined, stroke: Stroke | undefined, flipH: boolean, flipV: boolean, ctx: DrawCtx, effects?: string): string {
  const defs: string[] = [paint?.defs ?? ''];
  let markers = '';
  if (stroke?.head) { const id = ctx.uid(); defs.push(marker(id, stroke.head, stroke.color, stroke.width, true)); markers += ` marker-start="url(#${id})"`; }
  if (stroke?.tail) { const id = ctx.uid(); defs.push(marker(id, stroke.tail, stroke.color, stroke.width, false)); markers += ` marker-end="url(#${id})"`; }
  const tf = flipH || flipV ? ` transform="translate(${flipH ? w : 0},${flipV ? h : 0}) scale(${flipH ? -1 : 1},${flipV ? -1 : 1})"` : '';
  const body = paths.map((p) => {
    let fill = p.fill === 'none' ? 'none' : paint?.fill ?? 'none';
    let extra = '';
    if (p.fill === 'darken' || p.fill === 'darkenLess') extra = `<path d="${p.d}" fill="#000" fill-opacity="${p.fill === 'darken' ? 0.4 : 0.2}"/>`;
    if (p.fill === 'lighten' || p.fill === 'lightenLess') extra = `<path d="${p.d}" fill="#fff" fill-opacity="${p.fill === 'lighten' ? 0.4 : 0.2}"/>`;
    if (fill === undefined) fill = 'none';
    const s = stroke && p.stroke ? ` stroke="${stroke.color}" stroke-opacity="${stroke.opacity}" stroke-width="${stroke.width}" stroke-linecap="${stroke.cap}" stroke-linejoin="${stroke.join}"${stroke.dash ? ` stroke-dasharray="${stroke.dash}"` : ''}${markers}` : '';
    return `<path d="${p.d}" fill="${fill}"${paint?.opacity !== undefined && paint.opacity < 1 ? ` fill-opacity="${paint.opacity}"` : ''}${s}/>${extra}`;
  }).join('');
  const pad = Math.ceil((stroke?.width ?? 0) * 4 + 2);
  return `<svg class="dr-geom" xmlns="http://www.w3.org/2000/svg" width="${w + pad * 2}" height="${h + pad * 2}" viewBox="${-pad} ${-pad} ${w + pad * 2} ${h + pad * 2}" style="position:absolute;left:${-pad}px;top:${-pad}px;overflow:visible${effects ? `;filter:${effects}` : ''}" aria-hidden="true"><defs>${defs.join('')}</defs><g${tf}>${body}</g></svg>`;
}

function effectsCss(spPr: XNode[], style: XNode | undefined, ctx: DrawCtx): string | undefined {
  const eff = firstKid(spPr, 'effectLst');
  void style; // theme effect styles (effectRef) are not applied: they are mostly subtle 3-D bevels
  const sh = kid(eff, 'outerShdw');
  if (!sh) return undefined;
  const c = color(sh, ctx) ?? { hex: '000000', alpha: 0.35 };
  const dist = px(Number(attr(sh, 'dist') ?? 38100)), dir = (Number(attr(sh, 'dir') ?? 2700000) / 60000) * Math.PI / 180, blur = px(Number(attr(sh, 'blurRad') ?? 38100));
  return `drop-shadow(${(Math.cos(dir) * dist).toFixed(1)}px ${(Math.sin(dir) * dist).toFixed(1)}px ${(blur / 2).toFixed(1)}px ${css(c)})`;
}

/** Render one shape-tree element. Returns undefined for elements that produce no output. */
export function renderNode(n: XNode, ctx: DrawCtx, space: Space = IDENTITY, z = 0): HTMLElement | undefined {
  switch (n.local) {
    case 'sp': case 'cxnSp': return renderSp(n, ctx, space, z);
    case 'pic': return renderPic(n, ctx, space, z);
    case 'grpSp': return renderGroup(n, ctx, space, z);
    case 'graphicFrame': return renderFrame(n, ctx, space, z);
    case 'AlternateContent': {
      const choice = kid(n, 'Choice');
      const known = (x?: XNode) => !!x && kids(x).some((k) => ['sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'].includes(k.local));
      const pick = known(choice) && !/(p14|p15|a14)/.test(attr(choice, 'Requires') ?? '') ? choice : kid(n, 'Fallback') ?? choice;
      const wrap = document.createElement('div');
      wrap.className = 'dr-alt';
      for (const k of kids(pick)) { const e = renderNode(k, ctx, space, z); if (e) wrap.append(e); }
      return wrap.childElementCount ? wrap : undefined;
    }
    case 'contentPart': return undefined; // ink — not rendered
    default: return undefined;
  }
}

function idAttrs(e: HTMLElement, n: XNode) {
  const nv = cNvPr(n);
  const id = attr(nv, 'id');
  if (id) e.dataset.spid = id;
  const name = attr(nv, 'name');
  if (name) e.dataset.name = name;
  const descr = attr(nv, 'descr');
  if (descr) e.setAttribute('aria-label', descr);
  if (attr(nv, 'hidden') === '1') e.style.display = 'none';
}

function renderSp(sp: XNode, ctx: DrawCtx, space: Space, z: number): HTMLElement | undefined {
  const inh = ctx.inherit(sp);
  const spPr = inh.spPr;
  const xf = firstKid(spPr, 'xfrm');
  const b0 = xfrmBox(xf);
  if (!b0) return undefined;
  const b = mapBox(b0, space);
  const el = document.createElement('div');
  el.className = 'dr-sp';
  idAttrs(el, sp);
  place(el, b, z);
  const geomSrc = spPr.find((s) => kid(s, 'prstGeom') || kid(s, 'custGeom'));
  const { paths, unknown } = geometryFor(geomSrc, b.w, b.h);
  if (unknown) ctx.warn(`Preset shape "${unknown}" approximated as rectangle`);
  const style = inh.style;
  const fillRef = kid(style, 'fillRef');
  let fill = findFill(spPr);
  let ph: ResolvedColor | undefined;
  if (!fill && fillRef) {
    ph = color(fillRef, ctx);
    const idx = Number(attr(fillRef, 'idx') ?? 0);
    fill = idx >= 1001 ? ctx.theme.bgFillStyles[idx - 1001] : idx > 0 ? ctx.theme.fillStyles[idx - 1] : undefined;
  }
  const paint = svgPaint(fill, ctx, b.w, b.h, ph);
  const stroke = strokeOf(firstKid(spPr, 'ln'), kid(style, 'lnRef'), ctx);
  if ((paint && paint.fill !== 'none') || stroke) el.insertAdjacentHTML('beforeend', svgShape(paths, b.w, b.h, paint, stroke, b.flipH, b.flipV, ctx, effectsCss(spPr, style, ctx)));
  const tx = textBody(sp, b, ctx, inh);
  if (tx) el.append(tx);
  return el.childElementCount ? el : undefined;
}

function renderPic(pic: XNode, ctx: DrawCtx, space: Space, z: number): HTMLElement | undefined {
  const inh = ctx.inherit(pic);
  const spPr = inh.spPr;
  const b0 = xfrmBox(firstKid(spPr, 'xfrm'));
  if (!b0) return undefined;
  const b = mapBox(b0, space);
  const el = document.createElement('div');
  el.className = 'dr-pic';
  idAttrs(el, pic);
  place(el, b, z);
  const blipFill = kid(pic, 'blipFill');
  const blip = kid(blipFill, 'blip');
  const rid = attr(blip, 'r:embed') ?? attr(blip, 'embed');
  const rel = rid ? ctx.rels[rid] : undefined;
  // Prefer an SVG rendition when present (a:extLst/asvg:svgBlip).
  const svgBlip = descendants(blip, 'svgBlip')[0];
  const svgRel = svgBlip ? ctx.rels[attr(svgBlip, 'r:embed') ?? ''] : undefined;
  const target = svgRel?.target ?? rel?.target;
  const url = target ? ctx.media(target) : undefined;
  const nvPr = path(pic, 'nvPicPr', 'nvPr');
  const video = kid(nvPr, 'videoFile'), audio = kid(nvPr, 'audioFile');
  const media = descendants(nvPr, 'media')[0];
  const mediaRid = attr(video ?? audio ?? media, 'r:link') ?? attr(media, 'r:embed');
  const mediaRel = mediaRid ? ctx.rels[mediaRid] : undefined;
  if (mediaRel && (video || audio || media)) {
    const isAudio = !!audio || /\.(mp3|wav|m4a|wma|aac)$/i.test(mediaRel.target);
    const src = mediaRel.external ? mediaRel.target : ctx.media(mediaRel.target);
    const m = document.createElement(isAudio ? 'audio' : 'video');
    m.controls = true; m.preload = 'metadata';
    if (src) m.src = src;
    if (!isAudio && url) (m as HTMLVideoElement).poster = url;
    m.className = 'dr-media';
    el.append(m);
    if (/\.(wmv|avi|wma)$/i.test(mediaRel.target)) ctx.warn(`Media ${mediaRel.target.split('/').pop()} uses a codec browsers cannot play`);
    return el;
  }
  if (!url) { if (target) ctx.warn(`Image ${target} could not be loaded`); return undefined; }
  if (/\.(emf|wmf)$/i.test(target!)) { ctx.warn(`Vector image ${target!.split('/').pop()} (EMF/WMF) cannot be drawn by browsers`); el.classList.add('dr-pic-unsupported'); el.title = 'EMF/WMF image'; return el; }
  const src = kid(blipFill, 'srcRect');
  const l = Number(attr(src, 'l') ?? 0) / 100000, t = Number(attr(src, 't') ?? 0) / 100000, r = Number(attr(src, 'r') ?? 0) / 100000, bt = Number(attr(src, 'b') ?? 0) / 100000;
  const fw = b.w / Math.max(0.01, 1 - l - r), fh = b.h / Math.max(0.01, 1 - t - bt);
  const geomSrc = spPr.find((s) => kid(s, 'prstGeom') || kid(s, 'custGeom'));
  const { paths } = geometryFor(geomSrc, b.w, b.h);
  const clipId = ctx.uid();
  const isRect = !geomSrc || attr(kid(geomSrc, 'prstGeom'), 'prst') === 'rect';
  const alpha = kid(blip, 'alphaModFix') ? Number(attr(kid(blip, 'alphaModFix'), 'amt') ?? 100000) / 100000 : 1;
  const tf = b.flipH || b.flipV ? ` transform="translate(${b.flipH ? b.w : 0},${b.flipV ? b.h : 0}) scale(${b.flipH ? -1 : 1},${b.flipV ? -1 : 1})"` : '';
  const stroke = strokeOf(firstKid(spPr, 'ln'), kid(inh.style, 'lnRef'), ctx);
  const outline = stroke ? paths.map((p) => `<path d="${p.d}" fill="none" stroke="${stroke.color}" stroke-width="${stroke.width}"${stroke.dash ? ` stroke-dasharray="${stroke.dash}"` : ''}/>`).join('') : '';
  const fx = effectsCss(spPr, inh.style, ctx);
  el.insertAdjacentHTML('beforeend', `<svg xmlns="http://www.w3.org/2000/svg" width="${b.w}" height="${b.h}" viewBox="0 0 ${b.w} ${b.h}" style="position:absolute;inset:0;overflow:visible${fx ? `;filter:${fx}` : ''}" role="img"${attr(cNvPr(pic), 'descr') ? ` aria-label="${escAttr(attr(cNvPr(pic), 'descr')!)}"` : ''}>${isRect ? '' : `<defs><clipPath id="${clipId}">${paths.map((p) => `<path d="${p.d}"/>`).join('')}</clipPath></defs>`}<g${tf}><image href="${url}" x="${-l * fw}" y="${-t * fh}" width="${fw}" height="${fh}" preserveAspectRatio="none"${isRect ? '' : ` clip-path="url(#${clipId})"`}${alpha < 1 ? ` opacity="${alpha}"` : ''}/></g>${outline}</svg>`);
  if (isRect && (l || t || r || bt)) el.style.overflow = 'hidden';
  return el;
}

function escAttr(s: string) { return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!); }

function renderGroup(g: XNode, ctx: DrawCtx, space: Space, z: number): HTMLElement | undefined {
  const gp = kid(g, 'grpSpPr');
  const xf = kid(gp, 'xfrm');
  const b0 = xfrmBox(xf);
  const el = document.createElement('div');
  el.className = 'dr-grp';
  idAttrs(el, g);
  let inner = space;
  if (b0) {
    const b = mapBox(b0, space);
    place(el, b, z);
    if (b.flipH || b.flipV) el.style.transform = `${el.style.transform} scale(${b.flipH ? -1 : 1},${b.flipV ? -1 : 1})`;
    const chOff = kid(xf, 'chOff'), chExt = kid(xf, 'chExt');
    const cw = px(num(chExt, 'cx', 0)), ch = px(num(chExt, 'cy', 0));
    // Children are positioned relative to the group element.
    inner = { ox: 0, oy: 0, sx: cw ? b.w / cw : 1, sy: ch ? b.h / ch : 1, cx: px(num(chOff, 'x', 0)), cy: px(num(chOff, 'y', 0)) };
  } else el.style.cssText = 'position:absolute;inset:0;';
  const prevFill = ctx.groupFill;
  ctx.groupFill = findFill([gp]) ?? prevFill;
  let k = 0;
  for (const c of kids(g)) {
    if (c.local === 'nvGrpSpPr' || c.local === 'grpSpPr') continue;
    const e = renderNode(c, ctx, inner, k++);
    if (e) el.append(e);
  }
  ctx.groupFill = prevFill;
  return el.childElementCount ? el : undefined;
}

function renderFrame(fr: XNode, ctx: DrawCtx, space: Space, z: number): HTMLElement | undefined {
  const b0 = xfrmBox(kid(fr, 'xfrm')) ?? xfrmBox(firstKid(ctx.inherit(fr).spPr, 'xfrm'));
  if (!b0) return undefined;
  const b = mapBox(b0, space);
  const gd = path(fr, 'graphic', 'graphicData');
  const uri = attr(gd, 'uri') ?? '';
  const el = document.createElement('div');
  el.className = 'dr-frame';
  idAttrs(el, fr);
  place(el, b, z);
  if (uri.endsWith('/table')) {
    const tbl = kid(gd, 'tbl');
    if (tbl) el.append(renderTable(tbl, ctx, b));
    el.style.height = 'auto';
    return el;
  }
  if (uri.endsWith('/chart')) {
    const rid = attr(kid(gd, 'chart'), 'r:id');
    const rel = rid ? ctx.rels[rid] : undefined;
    const xml = rel ? ctx.readText(rel.target) : undefined;
    if (xml) {
      try { const m = parseChart(xml, ctx.theme); el.classList.add('dr-chart'); el.innerHTML = renderChartSvg(m, b.w, b.h, { font: cssFont(ctx.theme.minorFont) }); for (const u of m.unsupported ?? []) ctx.warn(`Chart type ${u} not rendered`); if (m.missingData) ctx.warn('A chart stores no cached values for its data, so some series are empty'); }
      catch (e) { ctx.warn(`Chart could not be rendered: ${(e as Error).message}`); }
    }
    return el;
  }
  if (uri.endsWith('/diagram')) {
    // SmartArt: render the pre-computed drawing (dsp) that Office stores alongside the data model.
    const dm = attr(kid(gd, 'relIds'), 'r:dm');
    const dataRel = dm ? ctx.rels[dm] : undefined;
    const dataXml = dataRel ? ctx.readText(dataRel.target) : undefined;
    const ext = dataXml?.match(/dataModelExt[^>]*relId="([^"]+)"/);
    let drawingTarget = ext ? ctx.rels[ext[1]]?.target : undefined;
    if (!drawingTarget) drawingTarget = Object.values(ctx.rels).find((r) => r.type === 'diagramDrawing')?.target;
    const dx = drawingTarget ? ctx.readText(drawingTarget) : undefined;
    if (dx) {
      const tree = descendants(root(parseXml(dx)), 'spTree')[0];
      const sub: DrawCtx = { ...ctx, rels: ctx.readRels(drawingTarget!), partPath: drawingTarget!, inherit: (sp) => ({ spPr: [kid(sp, 'spPr')!].filter(Boolean), bodyPr: [], lstStyles: [], style: kid(sp, 'style') }) };
      let k = 0;
      for (const c of kids(tree)) { if (c.local.startsWith('nv') || c.local === 'grpSpPr') continue; const e = renderNode(c, sub, IDENTITY, k++); if (e) el.append(e); }
      el.classList.add('dr-smartart');
    } else {
      ctx.warn('SmartArt without a stored drawing: showing its text only');
      const t = dataXml ? Array.from(dataXml.matchAll(/<a:t>([^<]*)<\/a:t>/g)).map((m) => m[1]).join(' · ') : '';
      el.textContent = t; el.classList.add('dr-smartart-text');
    }
    return el;
  }
  if (uri.endsWith('/ole') || uri.includes('presentationml/2006/ole')) {
    const ole = descendants(gd, 'oleObj')[0];
    const pic = descendants(ole ?? gd, 'pic')[0];
    if (pic) {
      const inner = renderPic({ ...pic, children: pic.children.map((c) => (typeof c !== 'string' && c.local === 'spPr' && !kid(c, 'xfrm') ? { ...c, children: [...c.children, kid(fr, 'xfrm')!].filter(Boolean) } : c)) }, ctx, IDENTITY, 0);
      if (inner) { inner.style.left = '0'; inner.style.top = '0'; el.append(inner); }
    } else ctx.warn('Embedded OLE object without preview image');
    return el;
  }
  ctx.warn(`Graphic frame type ${uri.split('/').pop()} not supported`);
  return undefined;
}


// ---- tables --------------------------------------------------------------------------------

function tableStyleFor(id: string | undefined, ctx: DrawCtx): XNode | undefined {
  if (!id) return undefined;
  const stored = ctx.tableStyles ? kids(ctx.tableStyles, 'tblStyle').find((s) => attr(s, 'styleId')?.toUpperCase() === id.toUpperCase()) : undefined;
  if (stored) return stored;
  // Not in ppt/tableStyles.xml: PowerPoint would use its built-in preset of that GUID.
  const builtin = builtinTableStyle(id);
  if (!builtin) ctx.warn(`Built-in table style ${id} is not stored in the file and is not one docrender carries; table shown unstyled`);
  return builtin;
}

function renderTable(tbl: XNode, ctx: DrawCtx, b: Box): HTMLElement {
  const t = document.createElement('table');
  t.className = 'dr-table';
  const tblPr = kid(tbl, 'tblPr');
  const flags = { firstRow: attr(tblPr, 'firstRow') === '1', lastRow: attr(tblPr, 'lastRow') === '1', firstCol: attr(tblPr, 'firstCol') === '1', lastCol: attr(tblPr, 'lastCol') === '1', bandRow: attr(tblPr, 'bandRow') === '1', bandCol: attr(tblPr, 'bandCol') === '1' };
  const styleId = textOf(kid(tblPr, 'tableStyleId')) || undefined;
  const ts = tableStyleFor(styleId, ctx);
  const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => px(num(c, 'w', 0)));
  const cg = document.createElement('colgroup');
  for (const w of cols) { const c = document.createElement('col'); c.style.width = `${w}px`; cg.append(c); }
  t.append(cg);
  t.style.width = `${cols.reduce((a, c) => a + c, 0) || b.w}px`;
  const rows = kids(tbl, 'tr');
  const tblFill = findFill([tblPr]);
  rows.forEach((tr, ri) => {
    const row = document.createElement('tr');
    row.style.height = `${px(num(tr, 'h', 0))}px`;
    kids(tr, 'tc').forEach((tc, ci) => {
      if (attr(tc, 'hMerge') === '1' || attr(tc, 'vMerge') === '1') return;
      const td = document.createElement('td');
      const gs = Number(attr(tc, 'gridSpan') ?? 1), rs = Number(attr(tc, 'rowSpan') ?? 1);
      if (gs > 1) td.colSpan = gs; if (rs > 1) td.rowSpan = rs;
      const tcPr = kid(tc, 'tcPr');
      // Table-style parts in increasing precedence.
      const parts: XNode[] = [];
      const part = (n: string) => { const p = kid(ts, n); if (p) parts.push(p); };
      if (ts) {
        part('wholeTbl');
        if (flags.bandRow && !(flags.firstRow && ri === 0)) part((ri - (flags.firstRow ? 1 : 0)) % 2 === 0 ? 'band1H' : 'band2H');
        if (flags.bandCol) part(ci % 2 === 0 ? 'band1V' : 'band2V');
        if (flags.firstCol && ci === 0) part('firstCol');
        if (flags.lastCol && ci === kids(tr, 'tc').length - 1) part('lastCol');
        if (flags.lastRow && ri === rows.length - 1) part('lastRow');
        if (flags.firstRow && ri === 0) part('firstRow');
      }
      const explicitBg = cssPaint(findFill([tcPr]), ctx);
      let styleBg: string | undefined;
      let textColor: string | undefined, bold: boolean | undefined;
      for (const p of parts) {
        const f = path(p, 'tcStyle', 'fill');
        const fill = f ? kids(f).find((k) => FILLS.includes(k.local)) : undefined;
        if (fill) styleBg = cssPaint(fill, ctx); // later (more specific) parts win
        const tcTx = kid(p, 'tcTxStyle');
        if (tcTx) {
          // A direct colour child overrides the fontRef's colour (presets write both: fontRef → black, schemeClr → lt1).
          const direct = kids(tcTx).find((k) => /Clr$/.test(k.local));
          const viaFont = kids(kid(tcTx, 'fontRef')).find((k) => /Clr$/.test(k.local));
          const c = direct ?? viaFont;
          if (c) textColor = css(color(c, ctx));
          if (attr(tcTx, 'b') === 'on') bold = true;
        }
        // borders from style
        const bd = path(p, 'tcStyle', 'tcBdr');
        for (const [side, css2] of [['left', 'borderLeft'], ['right', 'borderRight'], ['top', 'borderTop'], ['bottom', 'borderBottom'], ['insideH', ri > 0 ? 'borderTop' : ''], ['insideV', ci > 0 ? 'borderLeft' : '']] as const) {
          if (!css2) continue;
          const ln = path(bd, side, 'ln');
          const s = ln ? strokeOf(ln, undefined, ctx) : undefined;
          if (s) (td.style as unknown as Record<string, string>)[css2] = `${Math.max(1, s.width)}px solid ${s.color}`;
        }
      }
      const bg = explicitBg ?? styleBg ?? (tblFill ? cssPaint(tblFill, ctx) : undefined);
      if (bg) td.style.background = bg;
      for (const [k, css2] of [['lnL', 'borderLeft'], ['lnR', 'borderRight'], ['lnT', 'borderTop'], ['lnB', 'borderBottom']] as const) {
        const ln = kid(tcPr, k);
        if (!ln) continue;
        const s = strokeOf(ln, undefined, ctx);
        (td.style as unknown as Record<string, string>)[css2] = s ? `${Math.max(1, s.width)}px ${s.dash ? 'dashed' : 'solid'} ${s.color}` : 'none';
      }
      td.style.padding = `${px(Number(attr(tcPr, 'marT') ?? 45720))}px ${px(Number(attr(tcPr, 'marR') ?? 91440))}px ${px(Number(attr(tcPr, 'marB') ?? 45720))}px ${px(Number(attr(tcPr, 'marL') ?? 91440))}px`;
      const an = attr(tcPr, 'anchor');
      td.style.verticalAlign = an === 'ctr' ? 'middle' : an === 'b' ? 'bottom' : 'top';
      const tx = kid(tc, 'txBody');
      if (tx) renderParagraphs(td, tx, [kid(tx, 'lstStyle')].filter(Boolean) as XNode[], ctx, { fontScale: 1, lnSpcReduction: 0, tableText: { color: textColor ?? css(color({ name: 'a:schemeClr', local: 'schemeClr', attrs: { val: 'tx1' }, children: [] }, ctx)), bold } });
      row.append(td);
    });
    t.append(row);
  });
  return t;
}
