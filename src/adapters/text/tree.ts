// Virtualised collapsible tree (JSON/YAML values, XML elements). Only expanded nodes are
// flattened into rows, and only visible rows are in the DOM, so multi-hundred-MB JSON stays
// responsive.
import { VirtualList } from '../../core/virtual';
import type { XNode } from '../../core/xml';

export interface TreeNode {
  /** Row label builder. */
  render(row: HTMLElement, expanded: boolean): void;
  /** Children, computed lazily. */
  children?(): TreeNode[];
  /** Shown after the children when expanded (e.g. closing bracket / tag). */
  closing?(row: HTMLElement): void;
  /** Plain text for search. */
  text: string;
}

interface Row { node: TreeNode; depth: number; closing?: boolean; path: string }

export class TreeView {
  readonly el: HTMLDivElement;
  private list: VirtualList;
  private rows: Row[] = [];
  private expanded = new Set<string>();
  private hit = -1;
  private rowH = 20;

  constructor(private scroller: HTMLElement, private roots: TreeNode[], expandDepth = 2) {
    this.el = document.createElement('div');
    this.el.className = 'dr-tree';
    this.el.setAttribute('role', 'tree');
    // initial expansion
    const walk = (n: TreeNode, p: string, d: number) => { if (d >= expandDepth || !n.children) return; this.expanded.add(p); n.children().slice(0, 200).forEach((c, i) => walk(c, `${p}/${i}`, d + 1)); };
    roots.forEach((r, i) => walk(r, String(i), 0));
    this.flatten();
    this.list = new VirtualList(scroller, { count: this.rows.length, rowHeight: this.rowH, renderRow: (i) => this.renderRow(i) });
    this.el.append(this.list.el);
    this.el.addEventListener('click', (e) => {
      const t = (e.target as HTMLElement).closest<HTMLElement>('[data-toggle]');
      if (!t) return;
      this.toggle(t.dataset.toggle!);
    });
  }

  private flatten() {
    const out: Row[] = [];
    const visit = (n: TreeNode, depth: number, p: string) => {
      out.push({ node: n, depth, path: p });
      if (n.children && this.expanded.has(p)) {
        n.children().forEach((c, i) => visit(c, depth + 1, `${p}/${i}`));
        if (n.closing) out.push({ node: n, depth, closing: true, path: p });
      }
    };
    this.roots.forEach((r, i) => visit(r, 0, String(i)));
    this.rows = out;
  }

  private renderRow(i: number): HTMLElement {
    const r = this.rows[i];
    const row = document.createElement('div');
    row.className = 'dr-tree-row';
    row.setAttribute('role', 'treeitem');
    row.style.paddingLeft = `${r.depth * 16 + 18}px`;
    if (i === this.hit) row.classList.add('dr-row-hit');
    if (r.closing) { r.node.closing!(row); return row; }
    const exp = this.expanded.has(r.path);
    if (r.node.children) {
      const t = document.createElement('button');
      t.type = 'button';
      t.className = 'dr-tree-toggle';
      t.dataset.toggle = r.path;
      t.textContent = exp ? '▾' : '▸';
      t.setAttribute('aria-label', exp ? 'Collapse' : 'Expand');
      row.setAttribute('aria-expanded', String(exp));
      row.append(t);
    }
    r.node.render(row, exp);
    return row;
  }

  toggle(p: string) {
    if (this.expanded.has(p)) this.expanded.delete(p); else this.expanded.add(p);
    this.flatten();
    this.list.setCount(this.rows.length);
  }

  setZoom(z: number) { this.rowH = Math.round(20 * z); this.el.style.fontSize = `${13 * z}px`; this.list.setRowHeight(this.rowH); }

  /** Search the whole tree (including collapsed nodes); expands ancestors on reveal. */
  search(q: string, cs = false): { path: string; excerpt: string }[] {
    const needle = cs ? q : q.toLowerCase();
    const hits: { path: string; excerpt: string }[] = [];
    const visit = (n: TreeNode, p: string) => {
      if (hits.length >= 5000) return;
      const t = cs ? n.text : n.text.toLowerCase();
      if (t.includes(needle)) hits.push({ path: p, excerpt: n.text.slice(0, 120) });
      n.children?.().forEach((c, i) => visit(c, `${p}/${i}`));
    };
    this.roots.forEach((r, i) => visit(r, String(i)));
    return hits;
  }

  reveal(p: string) {
    const parts = p.split('/');
    for (let k = 1; k < parts.length; k++) this.expanded.add(parts.slice(0, k).join('/'));
    this.flatten();
    this.hit = this.rows.findIndex((r) => r.path === p && !r.closing);
    this.list.setCount(this.rows.length);
    if (this.hit >= 0) this.list.scrollToIndex(this.hit, 'center');
  }

  destroy() { this.list.destroy(); this.el.remove(); }
}

// ---- JSON-like values ----------------------------------------------------------------------

function span(cls: string, text: string) { const s = document.createElement('span'); s.className = cls; s.textContent = text; return s; }

export function valueNode(key: string | number | undefined, v: unknown): TreeNode {
  const keyEl = (row: HTMLElement) => { if (key !== undefined) { row.append(span(typeof key === 'number' ? 'dr-j-idx' : 'dr-j-key', typeof key === 'number' ? String(key) : JSON.stringify(key)), span('dr-j-punct', ': ')); } };
  if (v !== null && typeof v === 'object') {
    const isArr = Array.isArray(v);
    const entries = isArr ? (v as unknown[]).map((x, i) => [i, x] as const) : Object.entries(v as Record<string, unknown>);
    let kids: TreeNode[] | undefined;
    return {
      text: String(key ?? ''),
      children: () => (kids ??= entries.map(([k, x]) => valueNode(k, x))),
      render(row, exp) {
        keyEl(row);
        row.append(span('dr-j-punct', isArr ? '[' : '{'));
        if (!exp) { row.append(span('dr-j-summary', entries.length ? ` ${entries.length} ${isArr ? (entries.length === 1 ? 'item' : 'items') : entries.length === 1 ? 'key' : 'keys'} ` : ''), span('dr-j-punct', isArr ? ']' : '}')); }
      },
      closing(row) { row.append(span('dr-j-punct', isArr ? ']' : '}')); },
    };
  }
  const text = v === undefined ? 'undefined' : typeof v === 'string' ? JSON.stringify(v) : String(v);
  const cls = v === null ? 'dr-j-null' : typeof v === 'string' ? 'dr-j-str' : typeof v === 'number' || typeof v === 'bigint' ? 'dr-j-num' : typeof v === 'boolean' ? 'dr-j-bool' : 'dr-j-other';
  return {
    text: `${key ?? ''} ${typeof v === 'string' ? v : text}`,
    render(row) {
      keyEl(row);
      const s = span(cls, text.length > 2000 ? text.slice(0, 2000) + '…' : text);
      if (typeof v === 'string' && /^https?:\/\/\S+$/.test(v)) { const a = document.createElement('a'); a.href = v; a.target = '_blank'; a.rel = 'noopener noreferrer'; a.append(s); row.append(a); }
      else row.append(s);
    },
  };
}

// ---- XML elements --------------------------------------------------------------------------

export function xmlNode(n: XNode | string): TreeNode {
  if (typeof n === 'string') {
    const t = n.trim();
    return { text: t, render(row) { row.append(span('dr-x-text', t.length > 2000 ? t.slice(0, 2000) + '…' : t)); } };
  }
  const attrs = Object.entries(n.attrs);
  const tag = (row: HTMLElement, close = false) => {
    row.append(span('dr-x-punct', close ? '</' : '<'), span('dr-x-tag', n.name));
    if (!close) for (const [k, v] of attrs) row.append(' ', span('dr-x-attr', k), span('dr-x-punct', '="'), span('dr-x-val', v), span('dr-x-punct', '"'));
  };
  const content = n.children.filter((c) => typeof c !== 'string' || c.trim());
  const text = `${n.name} ${attrs.map(([k, v]) => `${k}=${v}`).join(' ')}`;
  if (!content.length) return { text, render(row) { tag(row); row.append(span('dr-x-punct', '/>')); } };
  if (content.length === 1 && typeof content[0] === 'string' && content[0].length < 200) {
    const t = (content[0] as string).trim();
    return { text: `${text} ${t}`, render(row) { tag(row); row.append(span('dr-x-punct', '>'), span('dr-x-text', t)); tag(row, true); row.append(span('dr-x-punct', '>')); } };
  }
  let kids: TreeNode[] | undefined;
  return {
    text,
    children: () => (kids ??= content.map(xmlNode)),
    render(row, exp) { tag(row); row.append(span('dr-x-punct', '>')); if (!exp) { row.append(span('dr-j-summary', ` … `)); tag(row, true); row.append(span('dr-x-punct', '>')); } },
    closing(row) { tag(row, true); row.append(span('dr-x-punct', '>')); },
  };
}
