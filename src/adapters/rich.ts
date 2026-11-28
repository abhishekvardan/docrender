// Markdown (markdown-it, CommonMark + GFM tables/strikethrough/task lists), HTML and images.
// All HTML is sanitised with DOMPurify; HTML documents render inside a sandboxed iframe with
// scripts disabled so a document can never execute code in the host page.
import type { AdapterDocument, RenderAdapter } from '../core/types';
import { el, PageTracker } from '../core/paging';

const DANGEROUS = 'script,iframe,frame,object,embed,applet,base,link[rel~="import"],meta[http-equiv],form';
/** Independent check of sanitiser output. DOMPurify depends on correct DOM traversal; in a broken
 *  environment it can return dangerous markup while reporting success. Returns undefined when
 *  anything executable survives, so callers can fail closed. */
export function verifySanitized(html: string): string | undefined {
  const t = document.createElement('template');
  t.innerHTML = html;
  const root = t.content ?? t;
  if (root.querySelector(DANGEROUS)) return undefined;
  for (const e of Array.from(root.querySelectorAll('*'))) {
    for (const a of Array.from(e.attributes)) {
      if (/^on/i.test(a.name)) return undefined;
      if (/^(href|src|xlink:href|action|formaction|srcdoc)$/i.test(a.name) && /^\s*(javascript|vbscript|data:(?!image\/(png|jpe?g|gif|webp)))/i.test(a.value)) return undefined;
    }
  }
  return html;
}

async function purify() { const m = await import('dompurify'); return (m.default ?? m) as typeof import('dompurify').default; }

export const markdownAdapter: RenderAdapter = {
  id: 'markdown-it',
  name: 'Markdown (markdown-it)',
  formats: ['md'],
  fidelity: 'native',
  async render(ctx): Promise<AdapterDocument> {
    const [{ default: MarkdownIt }, DOMPurify] = await Promise.all([import('markdown-it'), purify()]);
    let text = await ctx.source.text();
    // YAML front matter → metadata block
    let front: string | undefined;
    const fm = text.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n/);
    if (fm) { front = fm[1]; text = text.slice(fm[0].length); }
    const makeMd = (allowHtml: boolean) => {
      const md = new MarkdownIt({ html: allowHtml, linkify: true, typographer: false });
      // GFM task lists
      md.core.ruler.after('inline', 'tasks', (state) => {
        for (const t of state.tokens) {
          if (t.type !== 'inline' || !t.children?.length) continue;
          const first = t.children[0];
          const m = first.type === 'text' && first.content.match(/^\[([ xX])\]\s/);
          if (m) { first.content = first.content.slice(m[0].length); const box = new state.Token('html_inline', '', 0); box.content = `<input type="checkbox" disabled${m[1] !== ' ' ? ' checked' : ''}> `; t.children.unshift(box); }
        }
      });
      return md;
    };
    const slug = (s: string) => s.toLowerCase().trim().replace(/[^\p{L}\p{N}\s-]/gu, '').replace(/\s+/g, '-');
    // Raw HTML is allowed only when the sanitiser demonstrably works here; otherwise fail closed:
    // markdown-it with html:false escapes all HTML and still rejects javascript: links.
    let html = DOMPurify.isSupported ? verifySanitized(DOMPurify.sanitize(makeMd(true).render(text), { ADD_ATTR: ['target'], FORBID_TAGS: ['style', 'form'], USE_PROFILES: { html: true } })) : undefined;
    if (html === undefined) { ctx.warn('HTML sanitiser unavailable or ineffective here: raw HTML in Markdown is shown as text'); html = makeMd(false).render(text); }
    const root = ctx.container;
    root.classList.add('dr-scroll');
    const article = el('article', { class: 'dr-md' });
    if (front) { const pre = el('pre', { class: 'dr-frontmatter' }); pre.textContent = front; article.append(pre); }
    article.insertAdjacentHTML('beforeend', html);
    for (const a of Array.from(article.querySelectorAll('a[href^="http"]'))) { a.setAttribute('target', '_blank'); a.setAttribute('rel', 'noopener noreferrer'); }
    const heads = Array.from(article.querySelectorAll<HTMLElement>('h1,h2,h3,h4'));
    heads.forEach((h) => { h.id ||= slug(h.textContent ?? ''); });
    // Relative images/links resolve against the document URL when known.
    if (ctx.source.url) for (const img of Array.from(article.querySelectorAll('img'))) { const s = img.getAttribute('src'); if (s && !/^[a-z]+:/i.test(s)) img.src = new URL(s, ctx.source.url).href; }
    root.append(article);
    return {
      pageCount: 1,
      outline: heads.map((h) => ({ title: h.textContent ?? '', dest: h.id })),
      contentWidth: () => Math.min(900, article.scrollWidth + 64),
      destroy() { article.remove(); },
    };
  },
};

export const htmlAdapter: RenderAdapter = {
  id: 'html-sandbox',
  name: 'HTML (sandboxed)',
  formats: ['html'],
  fidelity: 'native',
  async render(ctx): Promise<AdapterDocument> {
    const DOMPurify = await purify();
    if (!DOMPurify.isSupported) throw new Error('HTML sanitiser unavailable in this environment');
    const raw = await ctx.source.text();
    const clean = verifySanitized(DOMPurify.sanitize(raw, { WHOLE_DOCUMENT: true, ADD_TAGS: ['style', 'link'], ADD_ATTR: ['target'], FORBID_TAGS: ['script', 'iframe', 'object', 'embed', 'form', 'base'] }));
    if (clean === undefined) throw new Error('HTML sanitiser ineffective in this environment');
    const frame = el('iframe', { class: 'dr-html-frame', title: ctx.source.name ?? 'HTML document', sandbox: 'allow-popups allow-popups-to-escape-sandbox allow-same-origin', referrerpolicy: 'no-referrer' });
    // allow-same-origin lets us measure height/search text; without allow-scripts nothing can run.
    frame.srcdoc = `<!doctype html>${ctx.source.url ? `<base href="${ctx.source.url.replace(/"/g, '%22')}" target="_blank">` : '<base target="_blank">'}${clean}`;
    const root = ctx.container;
    root.classList.add('dr-scroll');
    root.append(frame);
    await new Promise<void>((res) => { frame.onload = () => res(); setTimeout(res, 3000); });
    const resize = () => { const d = frame.contentDocument; if (d?.documentElement) frame.style.height = `${Math.max(400, d.documentElement.scrollHeight + 8)}px`; };
    resize();
    const ro = typeof ResizeObserver !== 'undefined' && frame.contentDocument?.body ? new ResizeObserver(resize) : undefined;
    if (ro && frame.contentDocument?.body) ro.observe(frame.contentDocument.body);
    return {
      pageCount: 1,
      getText: async () => frame.contentDocument?.body?.innerText ?? '',
      async search(q, o) {
        const t = frame.contentDocument?.body?.innerText ?? '';
        const hay = o?.caseSensitive ? t : t.toLowerCase(), n = o?.caseSensitive ? q : q.toLowerCase();
        const hits = [];
        for (let k = hay.indexOf(n); k >= 0 && hits.length < 2000; k = hay.indexOf(n, k + n.length)) hits.push({ index: hits.length, excerpt: t.slice(Math.max(0, k - 40), k + q.length + 40) });
        return hits;
      },
      revealHit(h) { (frame.contentWindow as unknown as { find?: (s: string) => boolean })?.find?.(h.excerpt.trim().slice(0, 40)); },
      destroy() { ro?.disconnect(); frame.remove(); },
    };
  },
};

export const imageAdapter: RenderAdapter = {
  id: 'image',
  name: 'Image',
  formats: ['image'],
  fidelity: 'native',
  async render(ctx): Promise<AdapterDocument> {
    const blob = await ctx.source.blob();
    const head = await ctx.source.head();
    const isSvg = /^\s*(<\?xml[^>]*>\s*)?(<!--[\s\S]*?-->\s*)*<svg/i.test(new TextDecoder().decode(head.subarray(0, 2048)));
    let url: string;
    if (isSvg) {
      // SVG can contain scripts; <img> never executes them, but sanitise anyway for downloads.
      const DOMPurify = await purify();
      if (!DOMPurify.isSupported) throw new Error('SVG sanitiser unavailable in this environment');
      const svg = verifySanitized(DOMPurify.sanitize(await blob.text(), { USE_PROFILES: { svg: true, svgFilters: true } }));
      if (svg === undefined) throw new Error('SVG sanitiser ineffective in this environment');
      url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
    } else url = URL.createObjectURL(blob);
    const root = ctx.container;
    root.classList.add('dr-scroll', 'dr-image-surface');
    const img = el('img', { class: 'dr-image', alt: ctx.source.name ?? 'image', draggable: 'false' });
    await new Promise<void>((res, rej) => { img.onload = () => res(); img.onerror = () => rej(new Error('Image could not be decoded by this browser')); img.src = url; });
    const w = img.naturalWidth || 800;
    const fig = el('figure', { class: 'dr-page' });
    fig.append(img);
    root.append(fig);
    const tracker = new PageTracker(root, () => [fig]);
    return {
      pageCount: 1,
      metadata: { width: img.naturalWidth, height: img.naturalHeight, type: blob.type },
      contentWidth: () => w,
      setZoom: (z) => { img.style.width = `${w * z}px`; },
      destroy() { tracker.destroy(); URL.revokeObjectURL(url); fig.remove(); },
    };
  },
};
