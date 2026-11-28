// PPTX — native PresentationML renderer. Each slide is rebuilt from its XML: slide → layout →
// master inheritance (placeholders, list styles, body properties, backgrounds, colour-map
// overrides), theme colours/fonts/format scheme, shapes/pictures/groups/tables/charts/SmartArt/
// media, speaker notes, slide transitions and build animations (presentation mode).
import type { AdapterDocument, RenderAdapter, RenderContext } from '../../core/types';
import { ZipArchive, UrlPool, resolvePath, mimeFromName } from '../../core/zip';
import { parseXml, root, kid, kids, attr, num, path, descendants, textOf, type XNode } from '../../core/xml';
import { parseTheme, type Theme } from '../ooxml/color';
import { renderNode, cssPaint, findFill, color, EMU_PX, type DrawCtx, type Rels, type Inherited } from '../ooxml/drawingml';
import { LazyMount, PageTracker, el } from '../../core/paging';
import { parseTiming, parseTransition, type SlideTiming, type Transition } from './anim';
import { SlideShow } from './show';

interface Part { path: string; x: XNode; rels: Rels }

export class PptxPackage {
  private parts = new Map<string, Part | null>();
  readonly theme: Theme;
  readonly slidePaths: string[];
  readonly size: { w: number; h: number };
  readonly defaultTextStyle?: XNode;
  readonly tableStyles?: XNode;

  constructor(readonly zip: ZipArchive) {
    const pkgRels = this.rels('');
    const presPath = Object.values(pkgRels).find((r) => r.type === 'officeDocument')?.target ?? 'ppt/presentation.xml';
    const pres = this.part(presPath);
    if (!pres) throw new Error(`Presentation part ${presPath} not found`);
    const sz = kid(pres.x, 'sldSz');
    this.size = { w: num(sz, 'cx', 9144000)! / EMU_PX, h: num(sz, 'cy', 6858000)! / EMU_PX };
    this.slidePaths = kids(kid(pres.x, 'sldIdLst'), 'sldId').map((s) => pres.rels[attr(s, 'r:id') ?? '']?.target).filter((t): t is string => !!t && zip.has(t));
    this.defaultTextStyle = kid(pres.x, 'defaultTextStyle');
    const themeRel = Object.values(pres.rels).find((r) => r.type === 'theme');
    const master0 = Object.values(pres.rels).find((r) => r.type === 'slideMaster');
    const masterTheme = master0 ? Object.values(this.part(master0.target)?.rels ?? {}).find((r) => r.type === 'theme') : undefined;
    this.theme = parseTheme(zip.text((masterTheme ?? themeRel)?.target ?? ''));
    const ts = Object.values(pres.rels).find((r) => r.type === 'tableStyles');
    if (ts) this.tableStyles = this.part(ts.target)?.x;
  }

  rels(partPath: string): Rels {
    const dir = partPath.split('/'); const file = dir.pop();
    const relPath = [...dir, '_rels', `${file}.rels`].join('/');
    const out: Rels = {};
    const x = this.zip.text(relPath);
    if (!x) return out;
    for (const r of kids(root(parseXml(x)), 'Relationship')) {
      const external = attr(r, 'TargetMode') === 'External';
      const t = attr(r, 'Target') ?? '';
      out[attr(r, 'Id')!] = { target: external ? t : resolvePath(partPath || '_', t).replace(/^_\//, ''), type: (attr(r, 'Type') ?? '').split('/').pop()!, external };
    }
    return out;
  }

  part(p: string): Part | undefined {
    if (this.parts.has(p)) return this.parts.get(p) ?? undefined;
    const t = this.zip.text(p);
    const part = t ? { path: p, x: root(parseXml(t))!, rels: this.rels(p) } : null;
    this.parts.set(p, part);
    return part ?? undefined;
  }

  related(p: Part, type: string): Part | undefined {
    const r = Object.values(p.rels).find((x) => x.type === type);
    return r ? this.part(r.target) : undefined;
  }
}

// ---- placeholders --------------------------------------------------------------------------

interface PhKey { type: string; idx?: string }
function phOf(n: XNode): PhKey | undefined {
  const nv = kids(n).find((k) => k.local.startsWith('nv'));
  const ph = kid(kid(nv, 'nvPr'), 'ph');
  if (!ph) return undefined;
  return { type: attr(ph, 'type') ?? 'body', idx: attr(ph, 'idx') };
}
const normType = (t: string) => (t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t);

function findPh(tree: XNode | undefined, key: PhKey, byIdx: boolean): XNode | undefined {
  if (!tree) return undefined;
  const all = descendants(tree, 'sp').concat(descendants(tree, 'pic'), descendants(tree, 'graphicFrame'));
  const withPh = all.map((n) => ({ n, k: phOf(n) })).filter((x) => x.k);
  if (byIdx && key.idx !== undefined) { const m = withPh.find((x) => x.k!.idx === key.idx); if (m) return m.n; }
  const t = normType(key.type);
  return withPh.find((x) => normType(x.k!.type) === t)?.n ?? (t === 'body' && key.idx !== undefined ? undefined : undefined);
}

function clrMapOf(master: Part | undefined, layout: Part | undefined, slide: Part): Record<string, string> {
  const base: Record<string, string> = { ...(kid(master?.x, 'clrMap')?.attrs ?? { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }) };
  for (const p of [layout, slide]) {
    const ov = kid(kid(p?.x, 'clrMapOvr'), 'overrideClrMapping');
    if (ov) Object.assign(base, ov.attrs);
  }
  for (const k of ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) base[k] ??= k;
  return base;
}

export interface SlideInfo { index: number; part: Part; layout?: Part; master?: Part; timing: SlideTiming; transition?: Transition; notes: string; title: string; hidden: boolean }

export function slideInfo(pkg: PptxPackage, i: number): SlideInfo {
  const part = pkg.part(pkg.slidePaths[i])!;
  const layout = pkg.related(part, 'slideLayout');
  const master = layout ? pkg.related(layout, 'slideMaster') : undefined;
  const notesPart = pkg.related(part, 'notesSlide');
  let notes = '';
  if (notesPart) {
    const body = descendants(notesPart.x, 'sp').find((s) => phOf(s)?.type === 'body');
    notes = kids(kid(body, 'txBody'), 'p').map((p) => descendants(p, 't').map(textOf).join('')).join('\n').trim();
  }
  const tree = path(part.x, 'cSld', 'spTree');
  const titleSp = descendants(tree, 'sp').find((s) => ['title', 'ctrTitle'].includes(phOf(s)?.type ?? ''));
  const title = titleSp ? descendants(titleSp, 't').map(textOf).join('').trim() : '';
  return { index: i, part, layout, master, timing: parseTiming(part.x), transition: parseTransition(part.x), notes, title, hidden: attr(part.x, 'show') === '0' };
}

// ---- slide rendering -----------------------------------------------------------------------

export function renderSlide(pkg: PptxPackage, info: SlideInfo, media: (p: string) => string | undefined, warn: (m: string) => void): HTMLElement {
  const { part, layout, master } = info;
  const clrMap = clrMapOf(master, layout, part);
  const theme = pkg.theme;
  let n = 0;
  const uidBase = `dr${Math.random().toString(36).slice(2, 7)}`;
  const masterStyles = kid(master?.x, 'txStyles');

  const inheritFor = (owner: Part) => (sp: XNode): Inherited => {
    const spPr = kid(sp, 'spPr') ?? kid(sp, 'grpSpPr');
    const key = phOf(sp);
    const out: Inherited = { spPr: spPr ? [spPr] : [], bodyPr: [], lstStyles: [], style: kid(sp, 'style') };
    if (key) {
      const chain: XNode[] = [];
      if (owner === part && layout) { const l = findPh(path(layout.x, 'cSld', 'spTree'), key, true); if (l) chain.push(l); }
      if (owner !== master && master) {
        const ref = chain[0] ? phOf(chain[0])! : key;
        const m = findPh(path(master.x, 'cSld', 'spTree'), ref, false);
        if (m) chain.push(m);
      }
      for (const c of chain) {
        const sp2 = kid(c, 'spPr'); if (sp2) out.spPr.push(sp2);
        const bp = kid(kid(c, 'txBody'), 'bodyPr'); if (bp) out.bodyPr.push(bp);
        const ls = kid(kid(c, 'txBody'), 'lstStyle'); if (ls) out.lstStyles.push(ls);
        if (!out.style && kid(c, 'style')) out.style = kid(c, 'style');
      }
      const t = normType(key.type);
      const ms = t === 'title' ? kid(masterStyles, 'titleStyle') : t === 'body' ? kid(masterStyles, 'bodyStyle') : kid(masterStyles, 'otherStyle');
      if (ms) out.lstStyles.push(ms);
    } else {
      if (pkg.defaultTextStyle) out.lstStyles.push(pkg.defaultTextStyle);
      const os = kid(masterStyles, 'otherStyle'); if (os) out.lstStyles.push(os);
    }
    return out;
  };

  const mkCtx = (owner: Part): DrawCtx => ({
    theme, clrMap, rels: owner.rels, partPath: owner.path, media,
    readText: (t) => pkg.zip.text(t), readRels: (t) => pkg.rels(t),
    inherit: inheritFor(owner), warn, uid: () => `${uidBase}-${n++}`, slideNumber: info.index + 1, tableStyles: pkg.tableStyles,
  });

  const slide = el('div', { class: 'dr-slide', role: 'img', 'aria-label': info.title || `Slide ${info.index + 1}`, style: `width:${pkg.size.w}px;height:${pkg.size.h}px` });
  // background: slide → layout → master
  for (const p of [part, layout, master]) {
    const bg = kid(kid(p?.x, 'cSld'), 'bg');
    if (!bg || !p) continue;
    const ctx = mkCtx(p);
    const bgPr = kid(bg, 'bgPr');
    const bgRef = kid(bg, 'bgRef');
    let paint: string | undefined;
    if (bgPr) paint = cssPaint(findFill([bgPr]), ctx);
    else if (bgRef) {
      const idx = Number(attr(bgRef, 'idx') ?? 0);
      const f = idx >= 1001 ? theme.bgFillStyles[idx - 1001] : idx > 0 ? theme.fillStyles[idx - 1] : undefined;
      paint = cssPaint(f, ctx, color(bgRef, ctx));
    }
    if (paint) { slide.style.background = paint; break; }
  }
  if (!slide.style.background) slide.style.background = '#fff';

  // shape trees: master (non-placeholder shapes) → layout (non-placeholder) → slide
  const showMaster = (p?: Part) => attr(p?.x, 'showMasterSp') !== '0';
  const layers: [Part | undefined, boolean][] = [];
  if (showMaster(part) && showMaster(layout)) layers.push([master, false]);
  if (showMaster(part)) layers.push([layout, false]);
  layers.push([part, true]);
  let z = 0;
  for (const [p, isSlide] of layers) {
    if (!p) continue;
    const ctx = mkCtx(p);
    const tree = path(p.x, 'cSld', 'spTree');
    for (const c of kids(tree)) {
      if (c.local === 'nvGrpSpPr' || c.local === 'grpSpPr') continue;
      if (!isSlide && phOf(c)) continue; // layout/master placeholders are prompts, not content
      // Shape ids are unique only within a part: tag the layer so animation targets resolve to the slide's own shapes.
      try { const e = renderNode(c, ctx, undefined, z++); if (e) { e.dataset.layer = isSlide ? 'slide' : p === layout ? 'layout' : 'master'; slide.append(e); } }
      catch (err) { warn(`Slide ${info.index + 1}: a shape failed to render (${(err as Error).message})`); }
    }
  }
  return slide;
}

// ---- adapter -------------------------------------------------------------------------------

export const pptxAdapter: RenderAdapter = {
  id: 'docrender-pptx',
  name: 'docrender PresentationML renderer',
  formats: ['pptx'],
  fidelity: 'high',
  priority: 10,
  async render(ctx: RenderContext): Promise<AdapterDocument> {
    const o = ctx.adapterOptions as { showNotes?: boolean; showHidden?: boolean };
    const zip = new ZipArchive(await ctx.source.bytes());
    const pkg = new PptxPackage(zip);
    if (!pkg.slidePaths.length) throw new Error('Presentation has no slides');
    const pool = new UrlPool();
    const urls = new Map<string, string>();
    const media = (p: string) => {
      if (urls.has(p)) return urls.get(p);
      const b = zip.blob(p, mimeFromName(p));
      const u = b ? pool.create(b) : undefined;
      if (u) urls.set(p, u);
      return u;
    };
    const infos = pkg.slidePaths.map((_, i) => slideInfo(pkg, i)).filter((s) => o.showHidden || !s.hidden);
    const root = ctx.container;
    root.classList.add('dr-paged', 'dr-slides');
    const list = el('div', { class: 'dr-pages dr-slide-list' });
    root.append(list);
    let zoom = 1;
    const frames = infos.map((info, i) => {
      const f = el('div', { class: 'dr-page dr-slide-frame', 'data-page-index': i, role: 'region', 'aria-label': `Slide ${i + 1}${info.title ? `: ${info.title}` : ''}` });
      const holder = el('div', { class: 'dr-slide-holder' });
      f.append(holder);
      if (o.showNotes && info.notes) f.append(el('div', { class: 'dr-notes' }, info.notes));
      list.append(f);
      return { f, holder, info, rendered: false };
    });
    const size = () => {
      for (const fr of frames) {
        fr.holder.style.width = `${pkg.size.w * zoom}px`;
        fr.holder.style.height = `${pkg.size.h * zoom}px`;
        const s = fr.holder.firstElementChild as HTMLElement | null;
        if (s) s.style.transform = `scale(${zoom})`;
      }
    };
    const fit = () => Math.min(1.5, Math.max(0.2, ((root.clientWidth || pkg.size.w + 48) - 48) / pkg.size.w));
    zoom = fit();
    size();
    const warn = (m: string) => ctx.warn(m);
    const lazy = new LazyMount(root, (e) => {
      const fr = frames.find((x) => x.f === e);
      if (!fr || fr.rendered) return;
      fr.rendered = true;
      const s = renderSlide(pkg, fr.info, media, warn);
      s.style.transform = `scale(${zoom})`;
      fr.holder.append(s);
    }, undefined, 1600);
    frames.forEach((fr) => lazy.observe(fr.f));
    const tracker = new PageTracker(root, () => frames.map((x) => x.f));
    let show: SlideShow | undefined;
    const present = (start = tracker.page) => {
      show?.close();
      show = new SlideShow(infos, pkg.size, (info) => renderSlide(pkg, info, media, warn), start, (i) => tracker.goTo(i));
    };
    const doc: AdapterDocument = {
      actions: { present: { label: 'Present', run: () => present() } },
      pageCount: frames.length,
      pageUnit: 'slide',
      pageLabels: infos.map((s, i) => s.title || `Slide ${i + 1}`),
      outline: infos.map((s, i) => ({ title: s.title || `Slide ${i + 1}`, page: i })),
      metadata: { slideSize: pkg.size, notes: infos.map((s) => s.notes), hasAnimations: infos.some((s) => s.timing.steps.length), transitions: infos.map((s) => s.transition?.type ?? null) },
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      setZoom: (z) => { const keep = tracker.page; zoom = z * fit(); size(); tracker.goTo(keep); },
      contentWidth: () => pkg.size.w * fit() + 48,
      getText: async () => infos.map((s, i) => `--- Slide ${i + 1} ---\n${descendants(path(s.part.x, 'cSld', 'spTree'), 't').map(textOf).join(' ')}${s.notes ? `\n[Notes] ${s.notes}` : ''}`).join('\n\n'),
      destroy() { show?.close(); lazy.destroy(); tracker.destroy(); pool.revokeAll(); },
    };
    // Search must see every slide: render all slide text lazily on first search.
    doc.search = async (q, opts) => {
      for (const fr of frames) if (!fr.rendered) { fr.rendered = true; const s = renderSlide(pkg, fr.info, media, warn); s.style.transform = `scale(${zoom})`; fr.holder.append(s); }
      const { DomSearch } = await import('../../core/engine');
      ds ??= new DomSearch(list);
      return ds.search(q, opts?.caseSensitive);
    };
    let ds: import('../../core/engine').DomSearch | undefined;
    doc.revealHit = (h) => ds?.reveal(h);
    return doc;
  },
};

export default pptxAdapter;
