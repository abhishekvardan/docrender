// PPTX (native PresentationML) and PPT (97-2003 text recovery) → compact text.
import { PptxPackage, slideInfo } from '../adapters/pptx/index';
import { extractPptText } from '../adapters/legacy';
import { parseChart } from '../adapters/ooxml/chart';
import { CompoundFile } from '../core/cfb';
import { ZipArchive } from '../core/zip';
import { kid, kids, attr, path, descendants, textOf, type XNode } from '../core/xml';
import { chartLines, clean } from './shared';

function paragraphs(txBody: XNode | undefined): { text: string; lvl: number }[] {
  return kids(txBody, 'p')
    .map((p) => ({ text: clean(descendants(p, 't').map(textOf).join('')), lvl: Number(attr(kid(p, 'pPr'), 'lvl') ?? 0) }))
    .filter((p) => p.text);
}

export function pptxToText(name: string, bytes: Uint8Array, chartDigits: number): string {
  const pkg = new PptxPackage(new ZipArchive(bytes));
  const out: string[] = [`# ${name}`];
  for (let i = 0; i < pkg.slidePaths.length; i++) {
    const info = slideInfo(pkg, i);
    out.push('', `## ${i + 1}${info.title ? `. ${clean(info.title)}` : ''}${info.hidden ? ' (hidden)' : ''}`);
    const walk = (n: XNode) => {
      for (const c of kids(n)) {
        if (c.local === 'grpSp') { walk(c); continue; }
        if (c.local === 'sp') {
          const ph = kid(kid(kid(c, 'nvSpPr'), 'nvPr'), 'ph');
          const phType = attr(ph, 'type') ?? (ph ? 'body' : '');
          if (phType === 'title' || phType === 'ctrTitle') continue; // already the heading
          if (phType === 'sldNum' || phType === 'dt' || phType === 'ftr') continue;
          const ps = paragraphs(kid(c, 'txBody'));
          const bullets = !!ph && phType !== 'subTitle' && ps.length > 1;
          for (const p of ps) out.push(bullets ? `${' '.repeat(p.lvl)}- ${p.text}` : p.text);
        } else if (c.local === 'graphicFrame') {
          const gd = path(c, 'graphic', 'graphicData');
          const tbl = kid(gd, 'tbl');
          if (tbl) for (const tr of kids(tbl, 'tr')) out.push(kids(tr, 'tc').map((tc) => clean(descendants(tc, 't').map(textOf).join(' '))).join('\t'));
          const chartRel = attr(kid(gd, 'chart'), 'r:id');
          if (chartRel) {
            const target = info.part.rels[chartRel]?.target;
            const xml = target ? pkg.zip.text(target) : undefined;
            if (xml) out.push(...chartLines(parseChart(xml, pkg.theme), chartDigits));
          }
        } else if (c.local === 'pic') {
          const descr = attr(kid(kid(c, 'nvPicPr'), 'cNvPr'), 'descr');
          out.push(`[picture${descr ? `: ${clean(descr)}` : ''}]`);
        }
      }
    };
    walk(path(info.part.x, 'cSld', 'spTree')!);
    if (info.notes) out.push(`notes: ${clean(info.notes)}`);
  }
  return out.join('\n');
}

export function pptToText(name: string, bytes: Uint8Array): string {
  const slides = extractPptText(new CompoundFile(bytes));
  const out: string[] = [`# ${name}`, '(PowerPoint 97-2003: text only)'];
  slides.forEach((s, i) => {
    const title = clean(s.title.join(' '));
    out.push('', `## ${i + 1}${title ? `. ${title}` : ''}`);
    for (const t of [...s.body, ...s.other]) for (const line of t.split(/\r|\n/)) if (clean(line)) out.push(clean(line));
    const notes = clean(s.notes.join(' '));
    if (notes) out.push(`notes: ${notes}`);
  });
  return out.join('\n');
}
