// PDF → compact text via PDF.js text positions: lines rebuilt from baselines, table cells
// tab-separated (by horizontal gaps), larger text marked as headings, running headers/footers
// (repeated in the page margins) removed once, long passages repeated verbatim collapsed.
import { clean, isNode } from './shared';

type PdfJs = typeof import('pdfjs-dist');

async function loadPdfJs(): Promise<PdfJs> {
  if (isNode()) {
    // The default build needs browser APIs; the legacy build is the one PDF.js supports in Node.
    const spec = 'pdfjs-dist/legacy/build/pdf.mjs';
    return (await import(/* @vite-ignore */ /* webpackIgnore: true */ spec)) as PdfJs;
  }
  const { loadPdfJs: viewerLoader } = await import('../adapters/pdf');
  return viewerLoader();
}

interface Item { str: string; x: number; y: number; w: number; h: number }
interface Line { text: string; h: number; margin: boolean }

export async function pdfToText(name: string, bytes: Uint8Array, opts: { collapseRepeats: boolean; password?: string }): Promise<string> {
  const pdfjs = await loadPdfJs();
  // PDF.js takes ownership of (detaches) the buffer it is given: pass a plain Uint8Array copy.
  const task = pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0, password: opts.password });
  let doc;
  try { doc = await task.promise; } catch (e) {
    if ((e as Error).name === 'PasswordException') throw new Error('PDF is password-protected (pass options.password)');
    throw e;
  }
  const pages: Line[][] = [];
  try {
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const [, y0, , y1] = page.view;
      const band = (y1 - y0) * 0.08;
      const tc = await page.getTextContent();
      const items: Item[] = [];
      for (const it of tc.items) {
        if (!('str' in it) || !it.str.trim()) continue;
        items.push({ str: it.str, x: it.transform[4], y: it.transform[5], w: it.width, h: it.height || Math.abs(it.transform[3]) });
      }
      items.sort((a, b) => b.y - a.y || a.x - b.x);
      const lines: Item[][] = [];
      for (const it of items) {
        const last = lines[lines.length - 1];
        if (last && Math.abs(last[0].y - it.y) < Math.max(2, it.h * 0.4)) last.push(it); else lines.push([it]);
      }
      pages.push(lines.map((l) => {
        l.sort((a, b) => a.x - b.x);
        let text = '';
        for (let i = 0; i < l.length; i++) {
          if (i) {
            const gap = l[i].x - (l[i - 1].x + l[i - 1].w);
            text += gap > Math.max(14, l[i].h * 1.6) ? '\t' : gap > l[i].h * 0.15 && !text.endsWith(' ') && !l[i].str.startsWith(' ') ? ' ' : '';
          }
          text += l[i].str;
        }
        return { text: text.split('\t').map(clean).join('\t'), h: Math.max(...l.map((x) => x.h)), margin: l[0].y < y0 + band || l[0].y > y1 - band };
      }));
      page.cleanup();
    }
  } finally {
    await task.destroy();
  }

  const norm = (s: string) => s.replace(/\d+/g, '#');
  const seen = new Map<string, number>();
  for (const pg of pages) for (const k of new Set(pg.filter((l) => l.margin).map((l) => norm(l.text)))) seen.set(k, (seen.get(k) ?? 0) + 1);
  const furniture = new Set([...seen.entries()].filter(([, n]) => pages.length >= 3 && n > pages.length / 2).map(([k]) => k));
  const heights = pages.flat().map((l) => l.h).sort((a, b) => a - b);
  const body = heights[Math.floor(heights.length / 2)] || 10;

  const out: string[] = [`# ${name}`];
  if (!heights.length) out.push('[no text layer: scanned or image-only PDF; needs OCR]');
  if (furniture.size) out.push(`removed from every page: ${[...furniture].map((f) => `"${f.replace(/\t/g, ' ')}"`).join(', ')}`);
  const firstSeen = new Map<string, number>();
  pages.forEach((pg, i) => {
    out.push('', `[p.${i + 1}]`);
    let repeatOf = 0;
    for (const l of pg) {
      if (l.margin && furniture.has(norm(l.text))) continue;
      const long = opts.collapseRepeats && l.text.length >= 60;
      const prev = long ? firstSeen.get(l.text) : undefined;
      if (prev !== undefined && prev !== i + 1) {
        if (repeatOf !== prev) { out.push(`[repeats p.${prev}]`); repeatOf = prev; }
        continue;
      }
      repeatOf = 0;
      if (long && prev === undefined) firstSeen.set(l.text, i + 1);
      out.push(l.h > body * 1.25 && l.text.length < 120 && !l.text.includes('\t') ? `## ${l.text}` : l.text);
    }
  });
  return out.join('\n');
}
