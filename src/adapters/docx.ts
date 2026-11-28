// DOCX — rendered by docx-preview (Apache-2.0) into paginated, styled HTML: page size/margins,
// sections, headers/footers, footnotes/endnotes, styles & numbering, tables, images, text boxes,
// tabs, embedded fonts, (optionally) tracked changes and comments.
// docrender adds: charts (docx-preview leaves them blank — we pre-render each c:chart part with
// the shared DrawingML chart engine and inject it as an SVG picture before rendering), page
// tracking/virtual navigation, zoom and search through the engine.
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import type { AdapterDocument, RenderAdapter } from '../core/types';
import { PageTracker, el } from '../core/paging';
import { parseTheme } from './ooxml/color';
import { parseChart, renderChartSvg } from './ooxml/chart';
import { resolvePath } from '../core/zip';

const EMU_PX = 9525;

/** Replace chart graphicData with pictures of pre-rendered charts. Returns undefined if none. */
export function inlineCharts(bytes: Uint8Array): { bytes: Uint8Array; count: number } | undefined {
  const files = unzipSync(bytes);
  const docPath = Object.keys(files).find((n) => /^word\/document\d*\.xml$/i.test(n)) ?? 'word/document.xml';
  const docXml = files[docPath] && strFromU8(files[docPath]);
  if (!docXml || !docXml.includes('drawingml/2006/chart')) return undefined;
  const relsPath = docPath.replace(/([^/]+)$/, '_rels/$1.rels');
  let rels = files[relsPath] ? strFromU8(files[relsPath]) : '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  const relTarget = (id: string) => {
    const m = rels.match(new RegExp(`<Relationship[^>]*Id="${id}"[^>]*>`));
    const t = m?.[0].match(/Target="([^"]+)"/)?.[1];
    return t ? resolvePath(docPath, t) : undefined;
  };
  const themePath = Object.keys(files).find((n) => /^word\/theme\/theme\d*\.xml$/i.test(n));
  const theme = parseTheme(themePath ? strFromU8(files[themePath]) : undefined);
  let count = 0;
  const out = docXml.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, (block) => {
    const chartTag = block.match(/<c:chart\b[^>]*?r:id="([^"]+)"[^>]*\/?>/);
    if (!chartTag) return block;
    const target = relTarget(chartTag[1]);
    const chartXml = target && files[target] ? strFromU8(files[target]) : undefined;
    if (!chartXml) return block;
    const ext = block.match(/<wp:extent\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
    const w = ext ? Math.round(+ext[1] / EMU_PX) : 480, h = ext ? Math.round(+ext[2] / EMU_PX) : 288;
    let svg: string;
    try { svg = renderChartSvg(parseChart(chartXml, theme), w, h); } catch { return block; }
    count++;
    const media = `word/media/docrender-chart-${count}.svg`;
    files[media] = strToU8(svg);
    const rid = `rIdDocrenderChart${count}`;
    rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/docrender-chart-${count}.svg"/></Relationships>`);
    const pic = `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${90000 + count}" name="Chart ${count}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * EMU_PX}" cy="${h * EMU_PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>`;
    return block.replace(/<a:graphicData\b[\s\S]*?<\/a:graphicData>/, pic);
  });
  if (!count) return undefined;
  files[docPath] = strToU8(out);
  files[relsPath] = strToU8(rels);
  // Make sure svg has a content type.
  const ctPath = '[Content_Types].xml';
  let ct = strFromU8(files[ctPath]);
  if (!/Extension="svg"/i.test(ct)) ct = ct.replace('</Types>', '<Default Extension="svg" ContentType="image/svg+xml"/></Types>');
  files[ctPath] = strToU8(ct);
  return { bytes: zipSync(files, { level: 0 }), count };
}

/** Paragraph style ids (as docx-preview class suffixes) whose pPr sets contextualSpacing, including
 *  inheritance through basedOn. */
export function contextualStyles(stylesXml: string): Set<string> {
  const own = new Map<string, { ctx?: boolean; basedOn?: string }>();
  for (const m of stylesXml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    if (!/w:type="paragraph"/.test(m[1])) continue;
    const id = m[1].match(/w:styleId="([^"]+)"/)?.[1];
    if (!id) continue;
    const pPr = m[2].match(/<w:pPr\b[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
    const cs = pPr.match(/<w:contextualSpacing\b([^>]*)\/?>/);
    own.set(id, { ctx: cs ? !/w:val="(0|false|off)"/.test(cs[1]) : undefined, basedOn: m[2].match(/<w:basedOn\s+w:val="([^"]+)"/)?.[1] });
  }
  const out = new Set<string>();
  for (const id of own.keys()) {
    let cur: string | undefined = id, v: boolean | undefined;
    for (let depth = 0; cur && depth < 20 && v === undefined; depth++) { v = own.get(cur)?.ctx; cur = own.get(cur)?.basedOn; }
    // docx-preview's class name escaping
    if (v) out.add(id.replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase());
  }
  return out;
}

/** Word's "Don't add space between paragraphs of the same style": docx-preview ignores it, which
 *  spreads every list item of Word's default list styles apart. */
function applyContextualSpacing(body: HTMLElement, styles: Set<string>, prefix: string) {
  if (!styles.size) return;
  const styleOf = (e: Element | null) => {
    if (!e || e.tagName !== 'P') return undefined;
    for (const c of e.classList) if (c.startsWith(`${prefix}_`) && styles.has(c.slice(prefix.length + 1))) return c;
    return undefined;
  };
  for (const p of body.querySelectorAll<HTMLElement>('p')) {
    const s = styleOf(p);
    if (!s) continue;
    const prev = p.previousElementSibling as HTMLElement | null;
    if (prev && styleOf(prev) === s) { prev.style.marginBottom = '0'; p.style.marginTop = '0'; }
  }
}

export const docxAdapter: RenderAdapter = {
  id: 'docx-preview',
  name: 'docx-preview',
  formats: ['docx'],
  fidelity: 'high',
  priority: 50,
  async render(ctx): Promise<AdapterDocument> {
    const o = ctx.adapterOptions as Partial<import('docx-preview').Options>;
    const { renderAsync } = await import('docx-preview');
    let bytes = await ctx.source.bytes();
    try { const r = inlineCharts(bytes); if (r) bytes = r.bytes; } catch (e) { ctx.warn(`Charts could not be pre-rendered: ${(e as Error).message}`); }
    const root = ctx.container;
    root.classList.add('dr-paged');
    const styleHost = el('div', { class: 'dr-docx-styles' });
    const body = el('div', { class: 'dr-docx' });
    root.append(styleHost, body);
    await renderAsync(new Blob([bytes as BlobPart]), body, styleHost, {
      className: 'docx',
      inWrapper: true,
      breakPages: true,
      ignoreLastRenderedPageBreak: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      renderChanges: false,
      renderComments: false,
      experimental: true,
      useBase64URL: false,
      ...o,
    });
    try {
      const styles = unzipSync(bytes, { filter: (f) => f.name === 'word/styles.xml' })['word/styles.xml'];
      if (styles) applyContextualSpacing(body, contextualStyles(strFromU8(styles)), o?.className ?? 'docx');
    } catch { /* cosmetic */ }
    const pages = Array.from(body.querySelectorAll<HTMLElement>('section.docx'));
    pages.forEach((p, i) => { p.dataset.pageIndex = String(i); p.classList.add('dr-page'); });
    const tracker = new PageTracker(root, () => pages);
    const headings = Array.from(body.querySelectorAll<HTMLElement>('h1, h2, h3, p[class*="heading"], p[class*="Heading"], p.docx_title'));
    const outline = headings.slice(0, 500).map((h) => ({ title: (h.textContent ?? '').trim(), page: Number(h.closest('section.docx')?.getAttribute('data-page-index') ?? 0) })).filter((x) => x.title);
    if (!pages.length) ctx.warn('docx-preview produced no pages');
    return {
      pageCount: Math.max(1, pages.length),
      pageUnit: 'page',
      outline,
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      contentWidth: () => Math.max(0, ...pages.slice(0, 3).map((p) => p.offsetWidth)) + 16,
      destroy() {
        tracker.destroy();
        // docx-preview creates blob: URLs for images and fonts; revoke them.
        for (const img of Array.from(body.querySelectorAll('img'))) if (img.src.startsWith('blob:')) URL.revokeObjectURL(img.src);
        styleHost.remove(); body.remove();
      },
    };
  },
};

export default docxAdapter;
