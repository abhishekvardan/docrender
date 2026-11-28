// OpenDocument text/presentation (content.xml) and EPUB (spine XHTML) → compact text, no DOM.
import { ZipArchive, resolvePath } from '../core/zip';
import { parseXml, root, kid, kids, attr, descendants, textOf, type XNode } from '../core/xml';
import { htmlToText } from './text';
import { clean } from './shared';

function inline(n: XNode, notes: string[]): string {
  let s = '';
  for (const c of n.children) {
    if (typeof c === 'string') { s += c; continue; }
    switch (c.local) {
      case 's': s += ' '.repeat(Number(attr(c, 'text:c') ?? 1)); break;
      case 'tab': s += '\t'; break;
      case 'line-break': s += ' '; break;
      case 'note': {
        notes.push(clean(kids(kid(c, 'note-body')).map((p) => inline(p, notes)).join(' ')));
        s += `[^${notes.length}]`;
        break;
      }
      case 'annotation': case 'tracked-changes': case 'bookmark': case 'bookmark-start': case 'bookmark-end': break;
      case 'frame': {
        const t = clean(textOf(kid(c, 'title')) || textOf(kid(c, 'desc')));
        if (kid(c, 'image')) s += ` [image${t ? `: ${t}` : ''}] `;
        else s += ' ' + kids(kid(c, 'text-box')).map((p) => inline(p, notes)).join(' ') + ' ';
        break;
      }
      default: s += inline(c, notes);
    }
  }
  return s;
}

function blocks(n: XNode, out: string[], notes: string[], depth = 0) {
  for (const c of kids(n)) {
    switch (c.local) {
      case 'h': {
        const t = clean(inline(c, notes));
        if (t) out.push(`${'#'.repeat(Math.min(Number(attr(c, 'text:outline-level') ?? 1) + 1, 6))} ${t}`);
        break;
      }
      case 'p': { const t = clean(inline(c, notes)); if (t) out.push(t); break; }
      case 'list': for (const item of kids(c, 'list-item')) {
        const lines: string[] = [];
        blocks(item, lines, notes, depth + 1);
        lines.forEach((l, i) => out.push(i === 0 && !l.startsWith('  ') && !l.startsWith('-') ? `${'  '.repeat(depth)}- ${l}` : l));
      } break;
      case 'table': for (const row of descendants(c, 'table-row')) {
        const cells: string[] = [];
        for (const cell of kids(row)) {
          if (cell.local !== 'table-cell' && cell.local !== 'covered-table-cell') continue;
          const t = cell.local === 'covered-table-cell' ? '' : clean(kids(cell).map((p) => inline(p, notes)).join(' '));
          const rep = Math.min(Number(attr(cell, 'table:number-columns-repeated') ?? 1), 64);
          for (let i = 0; i < rep; i++) cells.push(t);
        }
        while (cells.length && !cells[cells.length - 1]) cells.pop();
        if (cells.length) out.push(cells.join('\t'));
      } break;
      case 'section': case 'text': case 'index-body': blocks(c, out, notes, depth); break;
      case 'frame': { const t = clean(inline({ ...c, children: [c] }, notes)); if (t) out.push(t); break; }
      default: break;
    }
  }
}

export function odfToText(name: string, bytes: Uint8Array): string {
  const zip = new ZipArchive(bytes);
  const xml = zip.text('content.xml');
  if (!xml) throw new Error('content.xml not found');
  const body = kid(root(parseXml(xml, { keepWhitespace: true })), 'body');
  const out: string[] = [`# ${name}`];
  const notes: string[] = [];
  const pres = kid(body, 'presentation');
  if (pres) {
    kids(pres, 'page').forEach((page, i) => {
      out.push('', `## ${i + 1}${attr(page, 'draw:name') && !/^page\d+$/i.test(attr(page, 'draw:name')!) ? `. ${attr(page, 'draw:name')}` : ''}`);
      for (const frame of kids(page)) {
        if (frame.local === 'notes') continue;
        const tb = descendants(frame, 'text-box');
        for (const t of tb) blocks(t, out, notes);
        if (descendants(frame, 'image').length && !tb.length) out.push('[image]');
      }
      const note = kid(page, 'notes');
      const nt = note ? clean(descendants(note, 'p').map((p) => inline(p, notes)).join(' ')) : '';
      if (nt) out.push(`notes: ${nt}`);
    });
  } else {
    blocks(kid(body, 'text') ?? body!, out, notes);
  }
  if (notes.length) { out.push('', 'notes:'); notes.forEach((t, i) => out.push(`[^${i + 1}] ${t}`)); }
  return out.join('\n');
}

export function epubToText(name: string, bytes: Uint8Array): string {
  const zip = new ZipArchive(bytes);
  const container = zip.text('META-INF/container.xml');
  const opfPath = container ? attr(descendants(root(parseXml(container)), 'rootfile')[0], 'full-path') : undefined;
  const opfXml = opfPath ? zip.text(opfPath) : undefined;
  if (!opfPath || !opfXml) throw new Error('EPUB package document (OPF) not found');
  const opf = root(parseXml(opfXml))!;
  const title = clean(textOf(descendants(opf, 'title')[0]));
  const creator = clean(textOf(descendants(opf, 'creator')[0]));
  const manifest = new Map(kids(kid(opf, 'manifest'), 'item').map((i) => [attr(i, 'id') ?? '', { href: attr(i, 'href') ?? '', type: attr(i, 'media-type') ?? '' }]));
  const out: string[] = [`# ${name}`];
  if (title) out.push(`title: ${title}${creator ? ` · ${creator}` : ''}`);
  if (zip.has('META-INF/encryption.xml') && /EncryptedData/.test(zip.text('META-INF/encryption.xml') ?? '') && !/obfuscation/i.test(zip.text('META-INF/encryption.xml') ?? '')) {
    out.push('[DRM-protected: chapter text is encrypted]');
    return out.join('\n');
  }
  for (const ref of kids(kid(opf, 'spine'), 'itemref')) {
    const item = manifest.get(attr(ref, 'idref') ?? '');
    if (!item || !/html/.test(item.type)) continue;
    const html = zip.text(resolvePath(opfPath, decodeURIComponent(item.href)));
    const t = html ? htmlToText(html) : '';
    if (t) out.push('', t);
  }
  return out.join('\n');
}
