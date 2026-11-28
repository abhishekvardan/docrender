// Small, fast, DOM-free XML parser. It runs inside Web Workers (where DOMParser does not exist)
// and is ~5-10x faster than DOMParser on large OOXML parts because it builds plain objects.
// Supports elements, attributes, text, CDATA, comments, processing instructions, DOCTYPE
// (skipped), predefined + numeric entities. Not a validating parser.

export interface XNode {
  /** Qualified name as written, e.g. "a:rPr". */
  name: string;
  /** Local name without prefix, e.g. "rPr". */
  local: string;
  attrs: Record<string, string>;
  children: (XNode | string)[];
}

const ENT: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

export function decodeEntities(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e: string) => {
    if (e[0] === '#') {
      const cp = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      try { return String.fromCodePoint(cp); } catch { return m; }
    }
    return ENT[e] ?? m;
  });
}

function localOf(n: string) { const i = n.indexOf(':'); return i < 0 ? n : n.slice(i + 1); }

export function parseXml(src: string, opts: { keepWhitespace?: boolean } = {}): XNode {
  const root: XNode = { name: '#document', local: '#document', attrs: {}, children: [] };
  const stack: XNode[] = [root];
  let i = 0;
  const n = src.length;
  const keepWs = opts.keepWhitespace ?? false;
  while (i < n) {
    const lt = src.indexOf('<', i);
    if (lt < 0) { pushText(src.slice(i)); break; }
    if (lt > i) pushText(src.slice(i, lt));
    const c = src.charCodeAt(lt + 1);
    if (c === 33 /* ! */) {
      if (src.startsWith('<!--', lt)) { const e = src.indexOf('-->', lt + 4); i = e < 0 ? n : e + 3; continue; }
      if (src.startsWith('<![CDATA[', lt)) {
        const e = src.indexOf(']]>', lt + 9);
        const t = src.slice(lt + 9, e < 0 ? n : e);
        stack[stack.length - 1].children.push(t);
        i = e < 0 ? n : e + 3; continue;
      }
      // DOCTYPE, possibly with an internal subset [...]
      let depth = 0, k = lt + 2;
      for (; k < n; k++) { const ch = src[k]; if (ch === '[') depth++; else if (ch === ']') depth--; else if (ch === '>' && depth <= 0) break; }
      i = k + 1; continue;
    }
    if (c === 63 /* ? */) { const e = src.indexOf('?>', lt + 2); i = e < 0 ? n : e + 2; continue; }
    if (c === 47 /* / */) {
      const e = src.indexOf('>', lt + 2);
      const name = src.slice(lt + 2, e).trim();
      // Pop to the matching element (tolerates minor malformation).
      for (let s = stack.length - 1; s > 0; s--) if (stack[s].name === name) { stack.length = s; break; }
      i = e < 0 ? n : e + 1; continue;
    }
    // start tag
    let k = lt + 1;
    while (k < n && !isSpaceOrEnd(src.charCodeAt(k))) k++;
    const name = src.slice(lt + 1, k);
    const node: XNode = { name, local: localOf(name), attrs: {}, children: [] };
    // attributes
    for (;;) {
      while (k < n && isSpace(src.charCodeAt(k))) k++;
      const ch = src.charCodeAt(k);
      if (ch === 62 /* > */) { k++; stack[stack.length - 1].children.push(node); stack.push(node); break; }
      if (ch === 47 /* / */) { k += 2; stack[stack.length - 1].children.push(node); break; }
      if (k >= n) break;
      const as = k;
      while (k < n && src.charCodeAt(k) !== 61 && !isSpaceOrEnd(src.charCodeAt(k))) k++;
      const an = src.slice(as, k);
      while (k < n && isSpace(src.charCodeAt(k))) k++;
      if (src.charCodeAt(k) !== 61) { node.attrs[an] = ''; continue; }
      k++;
      while (k < n && isSpace(src.charCodeAt(k))) k++;
      const q = src[k];
      if (q === '"' || q === "'") {
        const e = src.indexOf(q, k + 1);
        node.attrs[an] = decodeEntities(src.slice(k + 1, e < 0 ? n : e));
        k = e < 0 ? n : e + 1;
      } else {
        const vs = k;
        while (k < n && !isSpaceOrEnd(src.charCodeAt(k))) k++;
        node.attrs[an] = decodeEntities(src.slice(vs, k));
      }
    }
    i = k;
  }
  return root;

  function pushText(t: string) {
    if (!keepWs && isAllSpace(t)) {
      // Whitespace-only text between elements is dropped, except inside text-bearing elements
      // where it is significant (w:t, a:t, text:span, ...): keep it if the parent preserves space.
      const p = stack[stack.length - 1];
      if (!(p.local === 't' || p.local === 'span' || p.local === 'p' || p.local === 'h' || p.attrs['xml:space'] === 'preserve')) return;
    }
    stack[stack.length - 1].children.push(decodeEntities(t));
  }
}

function isSpace(c: number) { return c === 32 || c === 9 || c === 10 || c === 13; }
function isSpaceOrEnd(c: number) { return isSpace(c) || c === 62 || c === 47; }
function isAllSpace(t: string) { for (let i = 0; i < t.length; i++) if (!isSpace(t.charCodeAt(i))) return false; return true; }

// ---- query helpers (by local name; namespace prefixes vary between producers) --------------

export function root(doc: XNode): XNode | undefined { return doc.children.find((c): c is XNode => typeof c !== 'string'); }

export function kids(n: XNode | undefined, local?: string): XNode[] {
  if (!n) return [];
  const out: XNode[] = [];
  for (const c of n.children) if (typeof c !== 'string' && (!local || c.local === local)) out.push(c);
  return out;
}

export function kid(n: XNode | undefined, local: string): XNode | undefined {
  if (!n) return undefined;
  for (const c of n.children) if (typeof c !== 'string' && c.local === local) return c;
  return undefined;
}

/** Path of local names: path(sp, 'spPr', 'xfrm', 'off'). */
export function path(n: XNode | undefined, ...locals: string[]): XNode | undefined {
  let cur = n;
  for (const l of locals) { cur = kid(cur, l); if (!cur) return undefined; }
  return cur;
}

/** Depth-first descendants with the given local name. */
export function descendants(n: XNode | undefined, local: string, out: XNode[] = []): XNode[] {
  if (!n) return out;
  for (const c of n.children) {
    if (typeof c === 'string') continue;
    if (c.local === local) out.push(c);
    descendants(c, local, out);
  }
  return out;
}

/** Attribute by exact name, or by local name when `name` has no prefix and no exact match. */
export function attr(n: XNode | undefined, name: string): string | undefined {
  if (!n) return undefined;
  const v = n.attrs[name];
  if (v !== undefined || name.includes(':')) return v;
  for (const k in n.attrs) if (localOf(k) === name) return n.attrs[k];
  return undefined;
}

export function num(n: XNode | undefined, name: string, dflt?: number): number | undefined {
  const v = attr(n, name);
  if (v === undefined || v === '') return dflt;
  const x = Number(v);
  return Number.isFinite(x) ? x : dflt;
}

export function textOf(n: XNode | string | undefined): string {
  if (n === undefined) return '';
  if (typeof n === 'string') return n;
  let s = '';
  for (const c of n.children) s += typeof c === 'string' ? c : textOf(c);
  return s;
}

/** OOXML boolean attribute semantics: absent → dflt, "0"/"false"/"off" → false. */
export function bool(n: XNode | undefined, name = 'val', dflt = true): boolean {
  if (!n) return false;
  const v = attr(n, name);
  if (v === undefined) return dflt;
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
}
