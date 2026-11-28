// EPUB 2/3 renderer. Publisher XHTML/CSS is rendered as-is (the book's own typography) inside
// sandboxed iframes with scripts disabled; every resource (CSS, images, fonts, SVG) is rewritten
// to blob URLs from the archive. Supports the OPF spine (linear and non-linear items), EPUB 3 nav
// and EPUB 2 NCX tables of contents, metadata, fixed-layout (pre-paginated) books, internal
// cross-chapter links, IDPF/Adobe font de-obfuscation, lazy chapter loading, and search across
// unloaded chapters.
import type { AdapterDocument, OutlineItem, RenderAdapter, SearchHit } from '../core/types';
import { ZipArchive, UrlPool, resolvePath, mimeFromName } from '../core/zip';
import { parseXml, root, kid, kids, attr, textOf, descendants, type XNode } from '../core/xml';
import { LazyMount, PageTracker, el } from '../core/paging';

interface Item { id: string; href: string; type: string; props: string[] }

async function sha1(s: string) { return new Uint8Array(await crypto.subtle.digest('SHA-1', new TextEncoder().encode(s))); }

export const epubAdapter: RenderAdapter = {
  id: 'docrender-epub',
  name: 'docrender EPUB renderer',
  formats: ['epub'],
  fidelity: 'native',
  priority: 10,
  async render(ctx): Promise<AdapterDocument> {
    const zip = new ZipArchive(await ctx.source.bytes());
    const container = zip.text('META-INF/container.xml');
    const opfPath = container?.match(/full-path="([^"]+)"/)?.[1];
    if (!opfPath || !zip.has(opfPath)) throw new Error('EPUB package document (OPF) not found');
    const opf = root(parseXml(zip.text(opfPath)!))!;
    const manifest = new Map<string, Item>();
    const byHref = new Map<string, Item>();
    for (const it of kids(kid(opf, 'manifest'), 'item')) {
      const item = { id: attr(it, 'id')!, href: resolvePath(opfPath, decodeURIComponent(attr(it, 'href') ?? '')), type: attr(it, 'media-type') ?? '', props: (attr(it, 'properties') ?? '').split(/\s+/) };
      manifest.set(item.id, item); byHref.set(item.href, item);
    }
    const spineEl = kid(opf, 'spine');
    const spine = kids(spineEl, 'itemref').map((r) => ({ item: manifest.get(attr(r, 'idref') ?? ''), linear: attr(r, 'linear') !== 'no' })).filter((s) => s.item && zip.has(s.item.href)) as { item: Item; linear: boolean }[];
    if (!spine.length) throw new Error('EPUB spine is empty');
    const md = kid(opf, 'metadata');
    const meta: Record<string, unknown> = {};
    for (const k of ['title', 'creator', 'language', 'publisher', 'date', 'identifier', 'description', 'rights']) { const v = descendants(md, k).map(textOf).filter(Boolean); if (v.length) meta[k] = v.length === 1 ? v[0] : v; }
    const fixed = descendants(md, 'meta').some((m) => attr(m, 'property') === 'rendition:layout' && textOf(m).trim() === 'pre-paginated');
    meta.layout = fixed ? 'pre-paginated' : 'reflowable';

    // ---- font de-obfuscation (encryption.xml) ----
    const enc = zip.text('META-INF/encryption.xml');
    const obfuscated = new Map<string, 'idpf' | 'adobe'>();
    if (enc) for (const d of descendants(root(parseXml(enc)), 'EncryptedData')) {
      const alg = attr(kid(d, 'EncryptionMethod'), 'Algorithm') ?? '';
      const uri = attr(descendants(d, 'CipherReference')[0], 'URI');
      if (!uri) continue;
      const p = resolvePath('_', decodeURIComponent(uri)).replace(/^_\//, '');
      if (alg.includes('idpf.org/2008/embedding')) obfuscated.set(p, 'idpf'); else if (alg.includes('ns.adobe.com/pdf/enc#RC')) obfuscated.set(p, 'adobe');
      else ctx.warn(`Encrypted resource ${p} (DRM) cannot be rendered`);
    }
    const uidId = attr(opf, 'unique-identifier');
    const uid = (descendants(md, 'identifier').find((i) => attr(i, 'id') === uidId) ?? descendants(md, 'identifier')[0]);
    const uidText = textOf(uid).trim();
    let idpfKey: Uint8Array | undefined;
    const adobeKey = (() => { const h = uidText.replace(/^urn:uuid:/i, '').replace(/-/g, ''); return /^[0-9a-f]{32}$/i.test(h) ? Uint8Array.from(h.match(/../g)!.map((x) => parseInt(x, 16))) : undefined; })();

    const pool = new UrlPool();
    const urls = new Map<string, string>();
    const cssCache = new Map<string, string>();
    const resource = async (p: string): Promise<string | undefined> => {
      if (urls.has(p)) return urls.get(p);
      let bytes = zip.bytes(p);
      if (!bytes) return undefined;
      const type = byHref.get(p)?.type || mimeFromName(p);
      const ob = obfuscated.get(p);
      if (ob) {
        bytes = bytes.slice();
        if (ob === 'idpf') { idpfKey ??= await sha1(uidText.replace(/[ \u0009\u000d\u000a]/g, '')); for (let i = 0; i < Math.min(1040, bytes.length); i++) bytes[i] ^= idpfKey[i % 20]; }
        else if (adobeKey) for (let i = 0; i < Math.min(1024, bytes.length); i++) bytes[i] ^= adobeKey[i % 16];
      }
      if (/css/.test(type)) {
        const css = await rewriteCss(new TextDecoder().decode(bytes), p);
        const u = pool.create(new Blob([css], { type: 'text/css' }));
        urls.set(p, u); return u;
      }
      const u = pool.create(new Blob([bytes as BlobPart], { type }));
      urls.set(p, u);
      return u;
    };
    const rewriteCss = async (css: string, base: string): Promise<string> => {
      if (cssCache.has(base)) return cssCache.get(base)!;
      const refs = Array.from(css.matchAll(/url\(\s*(['"]?)([^'")]+)\1\s*\)/g));
      const map = new Map<string, string>();
      for (const m of refs) { const ref = m[2]; if (/^(data|https?|blob):/i.test(ref) || ref.startsWith('#')) continue; const u = await resource(resolvePath(base, decodeURIComponent(ref.split('#')[0]))); if (u) map.set(m[0], `url("${u}")`); }
      let out = css;
      for (const [k, v] of map) out = out.split(k).join(v);
      // @import
      for (const m of Array.from(out.matchAll(/@import\s+(?:url\()?['"]([^'"]+)['"]\)?\s*;/g))) { const u = await resource(resolvePath(base, m[1])); if (u) out = out.replace(m[0], `@import url("${u}");`); }
      cssCache.set(base, out);
      return out;
    };

    // ---- TOC ----
    const outline: OutlineItem[] = [];
    const spineIndex = (href: string) => spine.findIndex((s) => s.item.href === href.split('#')[0]);
    const navItem = [...manifest.values()].find((i) => i.props.includes('nav'));
    if (navItem && zip.has(navItem.href)) {
      const nav = root(parseXml(zip.text(navItem.href)!));
      const tocNav = descendants(nav, 'nav').find((n) => /toc/.test(attr(n, 'epub:type') ?? attr(n, 'type') ?? '')) ?? descendants(nav, 'nav')[0];
      const walk = (ol: XNode | undefined): OutlineItem[] => kids(ol, 'li').map((li) => {
        const a = kid(li, 'a') ?? kid(li, 'span');
        const href = attr(a, 'href');
        const full = href ? resolvePath(navItem.href, decodeURIComponent(href)) : undefined;
        return { title: textOf(a).trim().replace(/\s+/g, ' '), page: full ? spineIndex(full) : undefined, dest: full, children: kid(li, 'ol') ? walk(kid(li, 'ol')) : undefined };
      });
      outline.push(...walk(kid(tocNav, 'ol')));
    } else {
      const ncxId = attr(spineEl, 'toc');
      const ncx = ncxId ? manifest.get(ncxId) : [...manifest.values()].find((i) => i.type === 'application/x-dtbncx+xml');
      if (ncx && zip.has(ncx.href)) {
        const walk = (n: XNode | undefined): OutlineItem[] => kids(n, 'navPoint').map((np) => {
          const src = attr(kid(np, 'content'), 'src');
          const full = src ? resolvePath(ncx.href, decodeURIComponent(src)) : undefined;
          return { title: textOf(kid(kid(np, 'navLabel'), 'text')).trim(), page: full ? spineIndex(full) : undefined, dest: full, children: kids(np, 'navPoint').length ? walk(np) : undefined };
        });
        outline.push(...walk(kid(root(parseXml(zip.text(ncx.href)!)), 'navMap')));
      }
    }

    // ---- chapter rendering ----
    const rootEl = ctx.container;
    rootEl.classList.add('dr-paged', 'dr-epub');
    const list = el('div', { class: 'dr-pages dr-epub-chapters' });
    rootEl.append(list);
    let zoom = 1;
    const chapters = spine.map((s, i) => {
      const wrap = el('section', { class: `dr-page dr-epub-chapter${s.linear ? '' : ' dr-epub-nonlinear'}`, 'data-page-index': i, 'aria-label': s.item.href.split('/').pop() });
      wrap.style.minHeight = fixed ? '0' : '60vh';
      list.append(wrap);
      return { wrap, spine: s, frame: undefined as HTMLIFrameElement | undefined, loading: undefined as Promise<HTMLIFrameElement> | undefined };
    });

    const load = (i: number): Promise<HTMLIFrameElement> => {
      const ch = chapters[i];
      if (ch.loading) return ch.loading;
      ch.loading = (async () => {
        const href = ch.spine.item.href;
        const raw = zip.text(href) ?? '';
        const isXhtml = /xhtml|xml/.test(ch.spine.item.type);
        let doc = new DOMParser().parseFromString(raw, isXhtml ? 'application/xhtml+xml' : 'text/html');
        if (doc.querySelector('parsererror')) doc = new DOMParser().parseFromString(raw, 'text/html');
        doc.querySelectorAll('script').forEach((s) => s.remove());
        // resources
        for (const elx of Array.from(doc.querySelectorAll('[src], img, image, link[href], [poster]'))) {
          for (const at of ['src', 'href', 'xlink:href', 'poster']) {
            const v = elx.getAttribute(at) ?? (at === 'xlink:href' ? elx.getAttributeNS('http://www.w3.org/1999/xlink', 'href') : null);
            if (!v || /^(data|https?|blob|mailto):/i.test(v) || v.startsWith('#')) continue;
            if (elx.tagName.toLowerCase() === 'a') continue;
            const target = resolvePath(href, decodeURIComponent(v.split('#')[0]));
            if (elx.tagName.toLowerCase() === 'link' && !/stylesheet/i.test(elx.getAttribute('rel') ?? '')) continue;
            const u = await resource(target);
            if (u) { if (at === 'xlink:href') elx.setAttributeNS('http://www.w3.org/1999/xlink', 'href', u); else elx.setAttribute(at, u); }
          }
        }
        for (const st of Array.from(doc.querySelectorAll('style'))) st.textContent = await rewriteCss(st.textContent ?? '', href + '#inline');
        for (const e of Array.from(doc.querySelectorAll('[style*="url("]'))) e.setAttribute('style', await rewriteCss(e.getAttribute('style') ?? '', href + '#attr' + Math.random()));
        const frame = el('iframe', { class: 'dr-epub-frame', title: (meta.title as string) ?? 'EPUB chapter', sandbox: 'allow-same-origin allow-popups allow-popups-to-escape-sandbox' });
        const html = doc.documentElement.outerHTML;
        const base = '<style>html,body{margin:0}body{padding:24px 32px;max-width:46em;margin:0 auto;line-height:1.5;overflow-wrap:break-word}img,svg,video{max-width:100%;height:auto}</style>';
        frame.srcdoc = `<!doctype html>${fixed ? html : html.replace(/<head([^>]*)>/i, `<head$1>${base}`)}`;
        ch.wrap.replaceChildren(frame);
        await new Promise<void>((res) => { frame.onload = () => res(); setTimeout(res, 4000); });
        const fd = frame.contentDocument;
        if (fd) {
          if (fixed) {
            const vp = fd.querySelector('meta[name="viewport"]')?.getAttribute('content') ?? '';
            const w = Number(vp.match(/width\s*=\s*(\d+)/)?.[1] ?? 768), h = Number(vp.match(/height\s*=\s*(\d+)/)?.[1] ?? 1024);
            frame.style.width = `${w}px`; frame.style.height = `${h}px`; frame.dataset.fw = String(w); frame.dataset.fh = String(h);
            applyZoom(frame);
          } else {
            const fit = () => { frame.style.height = `${Math.max(200, (fd.documentElement.scrollHeight || 600) + 4)}px`; };
            fit();
            if (typeof ResizeObserver !== 'undefined' && fd.body) new ResizeObserver(fit).observe(fd.body);
            for (const img of Array.from(fd.images)) img.addEventListener('load', fit);
            if (zoom !== 1) (fd.documentElement.style as CSSStyleDeclaration & { zoom: string }).zoom = String(zoom);
          }
          // internal links across chapters
          fd.addEventListener('click', (ev) => {
            const a = (ev.target as Element).closest?.('a[href]');
            if (!a) return;
            const v = a.getAttribute('href')!;
            if (/^(https?|mailto):/i.test(v)) { a.setAttribute('target', '_blank'); a.setAttribute('rel', 'noopener noreferrer'); return; }
            ev.preventDefault();
            const [file, frag] = v.split('#');
            const target = file ? resolvePath(href, decodeURIComponent(file)) : href;
            const idx = spineIndex(target);
            if (idx >= 0) void reveal(idx, frag);
          });
        }
        return frame;
      })();
      return ch.loading;
    };

    const applyZoom = (frame: HTMLIFrameElement) => {
      if (frame.dataset.fw) {
        const w = Number(frame.dataset.fw), h = Number(frame.dataset.fh);
        const avail = Math.max(200, (rootEl.clientWidth || w) - 48);
        const s = Math.min(1, avail / w) * zoom;
        frame.style.transform = `scale(${s})`; frame.style.transformOrigin = '0 0';
        (frame.parentElement as HTMLElement).style.width = `${w * s}px`;
        (frame.parentElement as HTMLElement).style.height = `${h * s}px`;
      } else if (frame.contentDocument) (frame.contentDocument.documentElement.style as CSSStyleDeclaration & { zoom: string }).zoom = String(zoom);
    };

    const tracker = new PageTracker(rootEl, () => chapters.map((c) => c.wrap));
    const lazy = new LazyMount(rootEl, (e) => { const i = Number(e.dataset.pageIndex); void load(i).catch((err) => ctx.warn(`Chapter ${i + 1}: ${(err as Error).message}`)); }, undefined, 1500);
    chapters.forEach((c) => lazy.observe(c.wrap));

    const reveal = async (i: number, frag?: string, text?: string) => {
      tracker.goTo(i);
      const frame = await load(i);
      const fd = frame.contentDocument;
      let target: Element | null = null;
      if (frag) target = fd?.getElementById(frag) ?? fd?.querySelector(`[name="${CSS.escape(frag)}"]`) ?? null;
      if (!target && text && fd) {
        const walker = fd.createTreeWalker(fd.body, NodeFilter.SHOW_TEXT);
        const needle = text.toLowerCase();
        for (let n = walker.nextNode(); n; n = walker.nextNode()) if ((n as Text).data.toLowerCase().includes(needle)) { target = n.parentElement; break; }
        if (target) { (target as HTMLElement).style.outline = '2px solid var(--dr-accent, #f5a524)'; setTimeout(() => ((target as HTMLElement).style.outline = ''), 2500); }
      }
      if (target) { const top = frame.getBoundingClientRect().top - rootEl.getBoundingClientRect().top + rootEl.scrollTop + (target as HTMLElement).getBoundingClientRect().top - 40; rootEl.scrollTo({ top }); }
    };

    const plain = new Map<number, string>();
    const chapterText = (i: number) => {
      if (!plain.has(i)) {
        const raw = zip.text(chapters[i].spine.item.href) ?? '';
        plain.set(i, raw.replace(/<(script|style)[\s\S]*?<\/\1>/gi, ' ').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/\s+/g, ' '));
      }
      return plain.get(i)!;
    };
    let lastQ = '';
    return {
      pageCount: chapters.length,
      pageUnit: fixed ? 'page' : 'chapter',
      outline,
      pageLabels: chapters.map((c, i) => outline.find((o) => o.page === i)?.title ?? `${fixed ? 'Page' : 'Chapter'} ${i + 1}`),
      metadata: meta,
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: async (i) => { tracker.goTo(i); await load(i); },
      setZoom: (z) => { zoom = z; for (const c of chapters) if (c.frame || c.loading) void c.loading?.then(applyZoom); },
      async search(q, o) {
        lastQ = q;
        const hits: SearchHit[] = [];
        const n = o?.caseSensitive ? q : q.toLowerCase();
        for (let i = 0; i < chapters.length && hits.length < 3000; i++) {
          const t = chapterText(i); const hay = o?.caseSensitive ? t : t.toLowerCase();
          for (let k = hay.indexOf(n); k >= 0 && hits.length < 3000; k = hay.indexOf(n, k + n.length)) hits.push({ index: hits.length, page: i, excerpt: t.slice(Math.max(0, k - 50), k + q.length + 50) });
        }
        return hits;
      },
      revealHit(h) { if (h.page !== undefined) void reveal(h.page, undefined, lastQ); },
      getText: async () => chapters.map((_, i) => chapterText(i)).join('\n\n'),
      destroy() { lazy.destroy(); tracker.destroy(); pool.revokeAll(); list.remove(); },
    };
  },
};

export default epubAdapter;
