// DrawingML / SpreadsheetML colour model: theme schemes, colour transforms
// (lumMod/lumOff/tint/shade/satMod/alpha...), the legacy indexed palette, and tint.
import { kid, kids, attr, type XNode, root, parseXml } from '../../core/xml';

export interface Theme {
  colors: Record<string, string>; // dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink (hex without #)
  majorFont: string;
  minorFont: string;
  majorEa?: string; minorEa?: string;
  /** Format-scheme fill/line styles referenced by style matrices (idx). Kept raw. */
  fillStyles: XNode[];
  lineStyles: XNode[];
  bgFillStyles: XNode[];
}

export const DEFAULT_THEME: Theme = {
  colors: { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' },
  majorFont: 'Calibri Light', minorFont: 'Calibri', fillStyles: [], lineStyles: [], bgFillStyles: [],
};

export function parseTheme(xml: string | undefined): Theme {
  if (!xml) return DEFAULT_THEME;
  const t = root(parseXml(xml));
  const el = kid(t, 'themeElements');
  const scheme = kid(el, 'clrScheme');
  const colors: Record<string, string> = { ...DEFAULT_THEME.colors };
  for (const c of kids(scheme)) {
    const v = kid(c, 'srgbClr') ? attr(kid(c, 'srgbClr'), 'val') : kid(c, 'sysClr') ? attr(kid(c, 'sysClr'), 'lastClr') ?? (attr(kid(c, 'sysClr'), 'val') === 'window' ? 'FFFFFF' : '000000') : undefined;
    if (v) colors[c.local] = v.toUpperCase();
  }
  const fonts = kid(el, 'fontScheme');
  const fmt = kid(el, 'fmtScheme');
  return {
    colors,
    majorFont: attr(kid(kid(fonts, 'majorFont'), 'latin'), 'typeface') || DEFAULT_THEME.majorFont,
    minorFont: attr(kid(kid(fonts, 'minorFont'), 'latin'), 'typeface') || DEFAULT_THEME.minorFont,
    majorEa: attr(kid(kid(fonts, 'majorFont'), 'ea'), 'typeface') || undefined,
    minorEa: attr(kid(kid(fonts, 'minorFont'), 'ea'), 'typeface') || undefined,
    fillStyles: kids(kid(fmt, 'fillStyleLst')),
    lineStyles: kids(kid(fmt, 'lnStyleLst')),
    bgFillStyles: kids(kid(fmt, 'bgFillStyleLst')),
  };
}

// ---- conversions ---------------------------------------------------------------------------

export function hexToRgb(h: string): [number, number, number] {
  const x = h.replace('#', '');
  return [parseInt(x.slice(0, 2), 16), parseInt(x.slice(2, 4), 16), parseInt(x.slice(4, 6), 16)];
}
const clamp = (v: number, a = 0, b = 1) => Math.min(b, Math.max(a, v));
export function rgbToHex(r: number, g: number, b: number) { return [r, g, b].map((v) => Math.round(clamp(v, 0, 255)).toString(16).padStart(2, '0')).join('').toUpperCase(); }

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}
function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255];
}

/** SpreadsheetML tint (-1..1) per ECMA-376 §18.8.19. */
export function applyTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const [h, s, l] = rgbToHsl(...hexToRgb(hex));
  const nl = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  return rgbToHex(...hslToRgb(h, s, clamp(nl)));
}

export interface ResolvedColor { hex: string; alpha: number }

export function css(c: ResolvedColor | undefined): string | undefined {
  if (!c) return undefined;
  if (c.alpha >= 1) return `#${c.hex}`;
  const [r, g, b] = hexToRgb(c.hex);
  return `rgba(${r},${g},${b},${+c.alpha.toFixed(3)})`;
}

const PRESET: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080',
  darkGray: 'A9A9A9', lightGray: 'D3D3D3', orange: 'FFA500', purple: '800080', navy: '000080', teal: '008080', silver: 'C0C0C0', maroon: '800000',
  darkBlue: '00008B', darkRed: '8B0000', darkGreen: '006400', cyan: '00FFFF', magenta: 'FF00FF', lime: '00FF00', brown: 'A52A2A', pink: 'FFC0CB',
  gold: 'FFD700', ltGray: 'D3D3D3', dkGray: 'A9A9A9', dkBlue: '00008B', dkRed: '8B0000', dkGreen: '006400',
};

/** Resolve a DrawingML colour choice element (srgbClr, schemeClr, sysClr, prstClr, scrgbClr,
 *  hslClr) including child transforms. `phClr` substitutes the placeholder colour of style refs. */
export function resolveColor(n: XNode | undefined, theme: Theme, opts: { phClr?: ResolvedColor; map?: Record<string, string> } = {}): ResolvedColor | undefined {
  if (!n) return undefined;
  let hex: string | undefined;
  let alpha = 1;
  switch (n.local) {
    case 'srgbClr': hex = attr(n, 'val'); break;
    case 'sysClr': hex = attr(n, 'lastClr') ?? (attr(n, 'val') === 'window' ? 'FFFFFF' : '000000'); break;
    case 'prstClr': hex = PRESET[attr(n, 'val') ?? ''] ?? '000000'; break;
    case 'scrgbClr': {
      const lin = (v: number) => { v = v / 100000; return (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055) * 255; };
      hex = rgbToHex(lin(+attr(n, 'r')!), lin(+attr(n, 'g')!), lin(+attr(n, 'b')!)); break;
    }
    case 'hslClr': hex = rgbToHex(...hslToRgb(+attr(n, 'hue')! / 21600000, +attr(n, 'sat')! / 100000, +attr(n, 'lum')! / 100000)); break;
    case 'schemeClr': {
      let key = attr(n, 'val') ?? 'tx1';
      if (key === 'phClr' && opts.phClr) { hex = opts.phClr.hex; alpha = opts.phClr.alpha; break; }
      const map = opts.map ?? { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
      key = map[key] ?? key;
      hex = theme.colors[key] ?? theme.colors[{ bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }[key] ?? ''] ?? '000000';
      break;
    }
    default: {
      // Colour wrapper element (e.g. a:solidFill, a:fgClr): descend.
      const inner = kids(n).find((k) => /Clr$/.test(k.local));
      return inner ? resolveColor(inner, theme, opts) : undefined;
    }
  }
  if (!hex) return undefined;
  let [r, g, b] = hexToRgb(hex);
  for (const t of kids(n)) {
    const v = Number(attr(t, 'val') ?? 0) / 100000;
    switch (t.local) {
      case 'alpha': alpha = v; break;
      case 'alphaMod': alpha *= v; break;
      case 'alphaOff': alpha += v; break;
      case 'lumMod': case 'lumOff': case 'satMod': case 'satOff': case 'hueMod': case 'hueOff': case 'hue': case 'sat': case 'lum': {
        let [h, s, l] = rgbToHsl(r, g, b);
        if (t.local === 'lumMod') l *= v; else if (t.local === 'lumOff') l += v; else if (t.local === 'satMod') s *= v; else if (t.local === 'satOff') s += v;
        else if (t.local === 'hueMod') h *= v; else if (t.local === 'hueOff') h += Number(attr(t, 'val')) / 21600000; else if (t.local === 'hue') h = Number(attr(t, 'val')) / 21600000;
        else if (t.local === 'sat') s = v; else l = v;
        [r, g, b] = hslToRgb(((h % 1) + 1) % 1, clamp(s), clamp(l));
        break;
      }
      case 'tint': { // DrawingML tint: blend toward white in linear space (approximation in sRGB)
        r = r + (255 - r) * (1 - v); g = g + (255 - g) * (1 - v); b = b + (255 - b) * (1 - v); break;
      }
      case 'shade': r *= v; g *= v; b *= v; break;
      case 'inv': r = 255 - r; g = 255 - g; b = 255 - b; break;
      case 'gray': { const y = 0.299 * r + 0.587 * g + 0.114 * b; r = g = b = y; break; }
      case 'comp': { const [h, s, l] = rgbToHsl(r, g, b); [r, g, b] = hslToRgb((h + 0.5) % 1, s, l); break; }
      default: break;
    }
  }
  return { hex: rgbToHex(r, g, b), alpha: clamp(alpha) };
}

// ---- SpreadsheetML colours -----------------------------------------------------------------

export const INDEXED: string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

/** <color rgb|theme|indexed|tint|auto> → '#RRGGBB' (undefined for auto / none). */
export function sheetColor(n: XNode | undefined, theme: Theme, indexedOverride?: string[]): string | undefined {
  if (!n) return undefined;
  if (attr(n, 'auto') === '1') return undefined;
  let hex: string | undefined;
  const rgb = attr(n, 'rgb');
  const th = attr(n, 'theme');
  const ix = attr(n, 'indexed');
  if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
  else if (th !== undefined) {
    const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
    hex = theme.colors[order[+th]] ?? '000000';
  } else if (ix !== undefined) {
    const i = +ix;
    if (i === 64 || i === 65) return undefined; // system foreground/background
    hex = (indexedOverride ?? INDEXED)[i];
  }
  if (!hex) return undefined;
  const tint = Number(attr(n, 'tint') ?? 0);
  return '#' + (tint ? applyTint(hex, tint) : hex.toUpperCase());
}
