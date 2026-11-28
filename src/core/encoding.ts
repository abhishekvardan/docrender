// Text encoding detection: BOM → strict UTF-8 validation → UTF-16 heuristics → Windows-1252.
// Good enough for the text/data formats; RTF and legacy Office carry their own code pages.

export function detectEncoding(b: Uint8Array): string {
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return 'utf-8';
  if (b[0] === 0xff && b[1] === 0xfe) return 'utf-16le';
  if (b[0] === 0xfe && b[1] === 0xff) return 'utf-16be';
  const n = Math.min(b.length, 64 * 1024);
  // UTF-16 without BOM: ASCII text has a zero in every other byte.
  let evenZero = 0, oddZero = 0;
  for (let i = 0; i + 1 < n; i += 2) { if (b[i] === 0) evenZero++; if (b[i + 1] === 0) oddZero++; }
  const pairs = n / 2;
  if (pairs > 4 && oddZero / pairs > 0.3 && evenZero / pairs < 0.05) return 'utf-16le';
  if (pairs > 4 && evenZero / pairs > 0.3 && oddZero / pairs < 0.05) return 'utf-16be';
  return isUtf8(b, n, n === b.length) ? 'utf-8' : 'windows-1252';
}

function isUtf8(b: Uint8Array, n: number, complete: boolean): boolean {
  let i = 0;
  while (i < n) {
    const c = b[i];
    if (c < 0x80) { i++; continue; }
    let len = 0;
    if ((c & 0xe0) === 0xc0 && c >= 0xc2) len = 1;
    else if ((c & 0xf0) === 0xe0) len = 2;
    else if ((c & 0xf8) === 0xf0 && c <= 0xf4) len = 3;
    else return false;
    if (i + len >= n) return !complete; // cut by the sniff window → assume fine; cut at real EOF → invalid
    for (let k = 1; k <= len; k++) if ((b[i + k] & 0xc0) !== 0x80) return false;
    i += len + 1;
  }
  return true;
}

// WHATWG windows-1252: bytes 0x80–0x9F map to typographic characters. Implemented here because
// some runtimes (e.g. Node's TextDecoder) alias windows-1252 to ISO-8859-1.
const CP1252_HIGH = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ';
export function decodeWindows1252(b: Uint8Array): string {
  let s = '';
  for (let i = 0; i < b.length; i += 8192) {
    const part = b.subarray(i, i + 8192);
    const codes = new Array<string>(part.length);
    for (let k = 0; k < part.length; k++) { const c = part[k]; codes[k] = c >= 0x80 && c <= 0x9f ? CP1252_HIGH[c - 0x80] : String.fromCharCode(c); }
    s += codes.join('');
  }
  return s;
}

// WHATWG maps the ISO-8859-1 / ASCII labels to windows-1252 too.
const LATIN1_ALIASES = new Set(['windows-1252', 'cp1252', 'x-cp1252', 'iso-8859-1', 'latin1', 'us-ascii', 'ascii']);

export function decodeText(b: Uint8Array, encoding?: string): string {
  const enc = (encoding || detectEncoding(b)).toLowerCase();
  if (LATIN1_ALIASES.has(enc)) return decodeWindows1252(b);
  try { return new TextDecoder(enc).decode(b); } catch { return new TextDecoder('utf-8').decode(b); }
}

/** Is this byte window plausibly text (vs. binary)? */
export function looksLikeText(b: Uint8Array): boolean {
  const enc = detectEncoding(b);
  if (enc.startsWith('utf-16')) return true;
  const n = Math.min(b.length, 8192);
  if (!n) return true;
  let bad = 0;
  for (let i = 0; i < n; i++) {
    const c = b[i];
    if (c === 0) return false;
    if (c < 9 || (c > 13 && c < 32 && c !== 27)) bad++;
  }
  return bad / n < 0.02;
}
