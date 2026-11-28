// Excel number-format engine (ECMA-376 §18.8.31 / Excel format codes). Supports:
// sections (pos;neg;zero;text), [Color] and [condition] tags, literals ("..", \x, _x, *x),
// 0 # ? digit placeholders, thousands separators and scaling, percent, scientific (E+/E-),
// fractions (# ?/?, # ??/16), text (@), dates/times (y m d h s, AM/PM, [h] [m] [s] elapsed,
// fractional seconds), the 1900 leap-year bug and the 1904 date system.

export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

export interface Formatted { text: string; color?: string }

interface Section { tokens: Tok[]; color?: string; cond?: { op: string; v: number }; kind: 'number' | 'date' | 'text' | 'general' }
type Tok =
  | { t: 'lit'; v: string }
  | { t: 'pad'; v: string }   // _x : space of width x
  | { t: 'fill'; v: string }  // *x : repeat (rendered once)
  | { t: 'num'; v: string }   // run of number pattern chars
  | { t: 'date'; v: string }
  | { t: 'ampm'; v: string }
  | { t: 'elapsed'; v: string }
  | { t: 'text' }
  | { t: 'general' };

const cache = new Map<string, Section[]>();

const COLORS: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#00ff00', blue: '#0000ff', yellow: '#ffff00', magenta: '#ff00ff', cyan: '#00ffff' };

function parse(code: string): Section[] {
  const hit = cache.get(code);
  if (hit) return hit;
  const sections: Section[] = [];
  let cur: Tok[] = [];
  let color: string | undefined, cond: Section['cond'];
  const flush = () => {
    const kind: Section['kind'] = cur.some((t) => t.t === 'date' || t.t === 'elapsed' || t.t === 'ampm') ? 'date'
      : cur.some((t) => t.t === 'num') ? 'number' : cur.some((t) => t.t === 'general') ? 'general' : cur.some((t) => t.t === 'text') ? 'text' : 'number';
    sections.push({ tokens: cur, color, cond, kind }); cur = []; color = undefined; cond = undefined;
  };
  let i = 0;
  const s = code;
  while (i < s.length) {
    const ch = s[i];
    if (ch === ';') { flush(); i++; continue; }
    if (ch === '"') { const e = s.indexOf('"', i + 1); cur.push({ t: 'lit', v: s.slice(i + 1, e < 0 ? s.length : e) }); i = e < 0 ? s.length : e + 1; continue; }
    if (ch === '\\') { cur.push({ t: 'lit', v: s[i + 1] ?? '' }); i += 2; continue; }
    if (ch === '_') { cur.push({ t: 'pad', v: s[i + 1] ?? ' ' }); i += 2; continue; }
    if (ch === '*') { cur.push({ t: 'fill', v: s[i + 1] ?? ' ' }); i += 2; continue; }
    if (ch === '[') {
      const e = s.indexOf(']', i);
      const inner = s.slice(i + 1, e);
      const low = inner.toLowerCase();
      if (/^h+$|^m+$|^s+$/.test(low)) cur.push({ t: 'elapsed', v: low });
      else if (COLORS[low]) color = COLORS[low];
      else if (/^color\s*\d+$/.test(low)) { /* palette colour index — ignored */ }
      else if (/^[<>=]/.test(inner)) { const m = inner.match(/^([<>]=?|=|<>)\s*(-?[\d.]+)/); if (m) cond = { op: m[1], v: parseFloat(m[2]) }; }
      // [$-409], [$€-x] locale/currency: keep the currency symbol
      else if (inner.startsWith('$')) { const sym = inner.slice(1).split('-')[0]; if (sym) cur.push({ t: 'lit', v: sym }); }
      i = e + 1; continue;
    }
    if (/^general/i.test(s.slice(i, i + 7))) { cur.push({ t: 'general' }); i += 7; continue; }
    if (/^(am\/pm|a\/p)/i.test(s.slice(i, i + 5))) { const m = s.slice(i).match(/^(am\/pm|a\/p)/i)!; cur.push({ t: 'ampm', v: m[0] }); i += m[0].length; continue; }
    if (ch === '@') { cur.push({ t: 'text' }); i++; continue; }
    if (/[yYdDhHsS]/.test(ch) || ((ch === 'm' || ch === 'M'))) {
      let j = i; while (j < s.length && s[j].toLowerCase() === ch.toLowerCase()) j++;
      cur.push({ t: 'date', v: s.slice(i, j).toLowerCase() }); i = j; continue;
    }
    if (/[0#?.,%Ee+\-/]/.test(ch) && !(ch === '-' && !cur.some((t) => t.t === 'num')) && !(ch === '+' && !/[Ee]$/.test((cur[cur.length - 1] as { v?: string })?.v ?? ''))) {
      if ((ch === 'E' || ch === 'e') && !/[+-]/.test(s[i + 1] ?? '')) { cur.push({ t: 'lit', v: ch }); i++; continue; }
      const last = cur[cur.length - 1];
      if (last && last.t === 'num') last.v += ch; else cur.push({ t: 'num', v: ch });
      i++; continue;
    }
    // Fixed fraction denominators: "# ??/16".
    if (/[1-9]/.test(ch) && /\/\d*$/.test((cur[cur.length - 1] as { v?: string })?.v ?? '') && cur[cur.length - 1]?.t === 'num') { (cur[cur.length - 1] as { v: string }).v += ch; i++; continue; }
    // A space directly between number placeholders belongs to the pattern (fractions "# ?/?").
    if (ch === ' ' && cur[cur.length - 1]?.t === 'num' && /[#0?]/.test(s[i + 1] ?? '')) { (cur[cur.length - 1] as { v: string }).v += ' '; i++; continue; }
    const last = cur[cur.length - 1];
    if (last && last.t === 'lit') last.v += ch; else cur.push({ t: 'lit', v: ch });
    i++;
  }
  flush();
  // Date tokens: 'm' after h or before s means minutes.
  for (const sec of sections) {
    const dt = sec.tokens.filter((t) => t.t === 'date' || t.t === 'elapsed') as { t: string; v: string }[];
    dt.forEach((t, k) => {
      if (t.t === 'date' && t.v[0] === 'm' && t.v.length <= 2) {
        const prev = dt.slice(0, k).reverse().find((x) => x.t === 'date' || x.t === 'elapsed');
        const next = dt.slice(k + 1).find((x) => x.t === 'date' || x.t === 'elapsed');
        if ((prev && prev.v[0] === 'h') || (next && next.v[0] === 's')) t.v = t.v.replace(/m/g, 'M'); // M = minutes
      }
    });
  }
  cache.set(code, sections);
  return sections;
}

export function isDateFormat(code: string): boolean {
  return parse(code).some((s) => s.kind === 'date');
}

/** Excel serial → calendar parts. Honors the 1900 leap-year bug (serial 60 = 1900-02-29). */
export function serialToParts(serial: number, date1904 = false) {
  let days = Math.floor(serial);
  let frac = serial - days;
  // Round to the nearest millisecond to avoid 59.9999s
  let ms = Math.round(frac * 86400000);
  if (ms >= 86400000) { ms -= 86400000; days++; }
  let y: number, mo: number, d: number, dow: number;
  if (!date1904 && days === 60) { y = 1900; mo = 1; d = 29; dow = 3; }
  else {
    const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    const adj = !date1904 && days > 60 ? days - 1 : days;
    const dt = new Date(base + adj * 86400000);
    y = dt.getUTCFullYear(); mo = dt.getUTCMonth(); d = dt.getUTCDate(); dow = dt.getUTCDay();
  }
  frac = ms / 86400000;
  const H = Math.floor(ms / 3600000), M = Math.floor((ms % 3600000) / 60000), S = Math.floor((ms % 60000) / 1000), MS = ms % 1000;
  return { y, mo, d, dow, H, M, S, MS, frac, days };
}

function pad(n: number, w: number) { return String(n).padStart(w, '0'); }

function fmtDate(sec: Section, v: number, date1904: boolean): string {
  const p = serialToParts(v, date1904);
  const hasAmPm = sec.tokens.some((t) => t.t === 'ampm');
  let out = '';
  const toks = sec.tokens;
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    switch (t.t) {
      case 'lit': out += t.v; break;
      case 'pad': out += ' '; break;
      case 'fill': break;
      case 'ampm': out += t.v.toLowerCase().startsWith('a/') ? (p.H < 12 ? 'A' : 'P') : (p.H < 12 ? 'AM' : 'PM'); break;
      case 'elapsed': {
        const total = v * 86400;
        out += t.v[0] === 'h' ? pad(Math.floor(total / 3600), t.v.length) : t.v[0] === 'm' ? pad(Math.floor(total / 60), t.v.length) : pad(Math.floor(total), t.v.length);
        break;
      }
      case 'num': {
        // fractional seconds after ss: ".0", ".00"
        const m = t.v.match(/^\.(0+)/);
        if (m) out += '.' + pad(Math.floor((p.MS / 1000) * 10 ** m[1].length), m[1].length) + t.v.slice(m[0].length);
        else out += t.v;
        break;
      }
      case 'date': {
        const c = t.v;
        if (c[0] === 'y') out += c.length <= 2 ? pad(p.y % 100, 2) : String(p.y);
        else if (c[0] === 'm') out += c.length === 1 ? String(p.mo + 1) : c.length === 2 ? pad(p.mo + 1, 2) : c.length === 3 ? MONTHS[p.mo].slice(0, 3) : c.length === 5 ? MONTHS[p.mo][0] : MONTHS[p.mo];
        else if (c[0] === 'M') out += c.length === 1 ? String(p.M) : pad(p.M, 2);
        else if (c[0] === 'd') out += c.length === 1 ? String(p.d) : c.length === 2 ? pad(p.d, 2) : c.length === 3 ? DAYS[p.dow].slice(0, 3) : DAYS[p.dow];
        else if (c[0] === 'h') { const h = hasAmPm ? ((p.H + 11) % 12) + 1 : p.H; out += c.length === 1 ? String(h) : pad(h, 2); }
        else if (c[0] === 's') {
          // seconds round when no fractional seconds are displayed
          const hasFrac = toks[k + 1]?.t === 'num' && /^\.0/.test((toks[k + 1] as { v: string }).v);
          const sVal = hasFrac ? p.S : Math.min(59, p.S + (p.MS >= 500 ? 1 : 0));
          out += c.length === 1 ? String(sVal) : pad(sVal, 2);
        }
        break;
      }
      default: break;
    }
  }
  return out;
}

function groupThousands(int: string) { return int.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

function fmtNumberPattern(pattern: string, v: number): string {
  // scaling: trailing commas divide by 1000 each
  let pat = pattern;
  let scale = 0;
  while (/,$/.test(pat.replace(/%+$/, ''))) { pat = pat.replace(/,(%*)$/, '$1'); scale++; }
  v = v / 1000 ** scale;
  const pct = (pat.match(/%/g) || []).length;
  v *= 100 ** pct;
  const core = pat.replace(/%/g, '');
  // fraction
  const fr = core.match(/^([#0?,]*)\s*([#0?]+)\/([#0?]+|\d+)$/);
  if (fr) return fmtFraction(v, fr[1], fr[2], fr[3]) + '%'.repeat(pct);
  // scientific
  const sci = core.match(/^([#0?.,]+)[Ee]([+-])([0#]+)$/);
  if (sci) {
    const [mInt, mDec = ''] = sci[1].split('.');
    const intDigits = (mInt.match(/[0#?]/g) || []).length || 1;
    const dec = (mDec.match(/[0#?]/g) || []).length;
    if (v === 0) return (0).toFixed(dec) + 'E' + (sci[2] === '+' ? '+' : '') + pad(0, sci[3].length);
    let exp = Math.floor(Math.log10(Math.abs(v)));
    // engineering notation when the integer part has >1 placeholder (##0.0E+0)
    if (intDigits > 1) exp = Math.floor(exp / intDigits) * intDigits;
    let mant = v / 10 ** exp;
    let ms = mant.toFixed(dec);
    if (Math.abs(parseFloat(ms)) >= 10 ** Math.max(1, intDigits)) { exp += intDigits; mant = v / 10 ** exp; ms = mant.toFixed(dec); }
    const es = (exp < 0 ? '-' : sci[2] === '+' ? '+' : '') + pad(Math.abs(exp), sci[3].length);
    return ms + 'E' + es;
  }
  const [intPat, decPat = ''] = core.split('.');
  const hasDot = core.includes('.');
  const decDigits = (decPat.match(/[0#?]/g) || []).length;
  const minDec = (decPat.match(/0/g) || []).length;
  let s = Math.abs(v).toFixed(decDigits);
  let [intStr, decStr = ''] = s.split('.');
  // trim optional decimals (#)
  if (decDigits > minDec) { let k = decStr.length; while (k > minDec && decStr[k - 1] === '0') k--; decStr = decStr.slice(0, k) + (decPat.includes('?') ? ' '.repeat(decStr.length - k) : ''); }
  const minInt = (intPat.match(/0/g) || []).length;
  if (intStr === '0' && minInt === 0) intStr = '';
  intStr = intStr.padStart(minInt, '0');
  if (intPat.includes(',')) intStr = groupThousands(intStr);
  // literal characters embedded in the integer pattern (e.g. phone formats 000-0000)
  const lit = intPat.replace(/[#0?,]/g, '');
  if (lit && /[0#]/.test(intPat) && !intPat.includes(',')) {
    const digits = intStr.split('');
    let out = '';
    for (let k = intPat.length - 1; k >= 0; k--) {
      const c = intPat[k];
      if (/[0#?]/.test(c)) out = (digits.pop() ?? (c === '0' ? '0' : c === '?' ? ' ' : '')) + out;
      else if (c !== ',') out = c + out;
    }
    intStr = digits.join('') + out;
  }
  s = intStr + (hasDot && (decStr.length || decPat.length) ? '.' + decStr : hasDot ? '.' : '');
  return s + '%'.repeat(pct);
}

function fmtFraction(v: number, intPat: string, numPat: string, denPat: string): string {
  const neg = v < 0; v = Math.abs(v);
  const whole = intPat.replace(/\s/g, '') ? Math.floor(v) : 0;
  const f = v - whole;
  let n: number, d: number;
  if (/^\d+$/.test(denPat)) { d = parseInt(denPat, 10); n = Math.round(f * d); }
  else {
    const maxD = 10 ** denPat.length - 1;
    // best rational approximation (Stern–Brocot / continued fraction)
    let best = [0, 1], err = Infinity;
    for (let den = 1; den <= maxD; den++) { const num = Math.round(f * den); const e = Math.abs(f - num / den); if (e < err - 1e-12) { err = e; best = [num, den]; } }
    [n, d] = best;
  }
  if (n === d && d) { return (neg ? '-' : '') + String(whole + 1); }
  const w = intPat.replace(/\s/g, '') ? (whole ? String(whole) : '') : '';
  if (n === 0) return (neg ? '-' : '') + (w || '0');
  const frac = `${String(n).padStart(numPat.length, ' ')}/${String(d).padEnd(denPat.length, ' ')}`;
  return (neg ? '-' : '') + (w ? w + ' ' : '') + frac;
}

export function formatGeneral(v: number): string {
  if (!Number.isFinite(v)) return String(v);
  if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
  const a = Math.abs(v);
  if (a !== 0 && (a >= 1e11 || a < 1e-9)) {
    const s = v.toExponential(5).replace(/\.?0+e/, 'e');
    return s.replace('e', 'E').replace(/E([+-])(\d)$/, 'E$10$2');
  }
  // General shows up to ~11 significant characters
  let s = v.toPrecision(10);
  if (s.includes('e')) s = String(parseFloat(s));
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  return s;
}

function pickSection(secs: Section[], v: number): { sec: Section; abs: boolean } {
  const hasCond = secs.some((s) => s.cond);
  if (hasCond) {
    for (const s of secs) {
      if (!s.cond) continue;
      const c = s.cond; const ok = c.op === '>' ? v > c.v : c.op === '>=' ? v >= c.v : c.op === '<' ? v < c.v : c.op === '<=' ? v <= c.v : c.op === '=' ? v === c.v : v !== c.v;
      if (ok) return { sec: s, abs: c.op.startsWith('<') && c.v <= 0 };
    }
    const rest = secs.filter((s) => !s.cond && s.kind !== 'text');
    return { sec: rest[0] ?? secs[secs.length - 1], abs: false };
  }
  const num = secs.filter((s) => s.kind !== 'text' || secs.length === 1);
  if (num.length >= 3 && v === 0) return { sec: num[2], abs: true };
  if (num.length >= 2 && v < 0) return { sec: num[1], abs: true };
  return { sec: num[0] ?? secs[0], abs: false };
}

export function formatValue(v: unknown, code: string | undefined, date1904 = false): Formatted {
  if (v === null || v === undefined || v === '') return { text: '' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (!code || /^general$/i.test(code)) return { text: typeof v === 'number' ? formatGeneral(v) : String(v) };
  const secs = parse(code);
  if (typeof v !== 'number') {
    const ts = secs.find((s) => s.kind === 'text') ?? (secs.length === 1 && secs[0].tokens.some((t) => t.t === 'text') ? secs[0] : undefined);
    if (!ts) return { text: String(v) };
    return { text: ts.tokens.map((t) => (t.t === 'text' ? String(v) : t.t === 'lit' ? t.v : t.t === 'pad' ? ' ' : '')).join(''), color: ts.color };
  }
  const { sec, abs } = pickSection(secs, v);
  const val = abs ? Math.abs(v) : v;
  if (sec.kind === 'date') {
    if (val < 0) return { text: '#'.repeat(8) };
    return { text: fmtDate(sec, val, date1904), color: sec.color };
  }
  if (sec.kind === 'general') {
    return { text: sec.tokens.map((t) => (t.t === 'general' ? formatGeneral(val) : t.t === 'lit' ? t.v : t.t === 'pad' ? ' ' : '')).join(''), color: sec.color };
  }
  // Number: only the first 'num' token carries the value; later ones are literal-ish.
  let out = '';
  let used = false;
  const neg = val < 0;
  for (const t of sec.tokens) {
    if (t.t === 'num' && !used) { out += fmtNumberPattern(t.v, Math.abs(val)); used = true; }
    else if (t.t === 'num') out += t.v.replace(/[#?]/g, '').replace(/0/g, '0');
    else if (t.t === 'lit') out += t.v;
    else if (t.t === 'pad') out += ' ';
    else if (t.t === 'text') out += String(val);
  }
  if (!used && sec.tokens.every((t) => t.t !== 'num')) {
    // section with only literals (e.g. "-" for zero) — show literals
  }
  if (neg && !abs) out = '-' + out;
  return { text: out, color: sec.color };
}
