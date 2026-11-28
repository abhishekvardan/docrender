// DrawingML geometry → SVG path data. Custom geometry (a:custGeom) is implemented fully
// (guides with the formula language, moveTo/lnTo/arcTo/quadBezTo/cubicBezTo/close, multiple
// paths with their own coordinate spaces). Preset geometry (a:prstGeom) covers the shapes
// that make up the overwhelming majority of real decks; unknown presets fall back to a rect
// and are reported.
import { kid, kids, attr, num, type XNode } from '../../core/xml';

export interface GeomPath { d: string; fill: 'norm' | 'none' | 'lighten' | 'darken' | 'lightenLess' | 'darkenLess'; stroke: boolean }

// ---- guide formula evaluator (ECMA-376 §20.1.9.11) -----------------------------------------
type Env = Record<string, number>;

function baseEnv(w: number, h: number): Env {
  const ss = Math.min(w, h), ls = Math.max(w, h);
  return {
    w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls,
    wd2: w / 2, wd3: w / 3, wd4: w / 4, wd5: w / 5, wd6: w / 6, wd8: w / 8, wd10: w / 10, wd12: w / 12, wd16: w / 16, wd32: w / 32,
    hd2: h / 2, hd3: h / 3, hd4: h / 4, hd5: h / 5, hd6: h / 6, hd8: h / 8, hd10: h / 10, hd12: h / 12, hd16: h / 16, hd32: h / 32,
    ssd2: ss / 2, ssd4: ss / 4, ssd6: ss / 6, ssd8: ss / 8, ssd16: ss / 16, ssd32: ss / 32,
    cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000,
  };
}

const ang = (a: number) => (a / 60000) * (Math.PI / 180);

function evalFmla(f: string, env: Env): number {
  const p = f.trim().split(/\s+/);
  const v = (s: string) => (s in env ? env[s] : Number(s) || 0);
  const [op, a, b, c] = p;
  switch (op) {
    case 'val': return v(a);
    case '*/': return (v(a) * v(b)) / (v(c) || 1);
    case '+-': return v(a) + v(b) - v(c);
    case '+/': return (v(a) + v(b)) / (v(c) || 1);
    case '?:': return v(a) > 0 ? v(b) : v(c);
    case 'abs': return Math.abs(v(a));
    case 'at2': return (Math.atan2(v(b), v(a)) * 180 / Math.PI) * 60000;
    case 'cat2': return v(a) * Math.cos(Math.atan2(v(c), v(b)));
    case 'sat2': return v(a) * Math.sin(Math.atan2(v(c), v(b)));
    case 'cos': return v(a) * Math.cos(ang(v(b)));
    case 'sin': return v(a) * Math.sin(ang(v(b)));
    case 'tan': return v(a) * Math.tan(ang(v(b)));
    case 'max': return Math.max(v(a), v(b));
    case 'min': return Math.min(v(a), v(b));
    case 'mod': return Math.sqrt(v(a) ** 2 + v(b) ** 2 + v(c) ** 2);
    case 'pin': return v(b) < v(a) ? v(a) : v(b) > v(c) ? v(c) : v(b);
    case 'sqrt': return Math.sqrt(v(a));
    default: return 0;
  }
}

function applyGuides(env: Env, gdLst: XNode | undefined) {
  for (const gd of kids(gdLst, 'gd')) env[attr(gd, 'name')!] = evalFmla(attr(gd, 'fmla') ?? 'val 0', env);
}

/** Build SVG paths from custom geometry, scaled to w×h. */
export function customGeometry(cust: XNode, w: number, h: number, av?: XNode): GeomPath[] {
  const env = baseEnv(w, h);
  applyGuides(env, kid(cust, 'avLst'));
  if (av) applyGuides(env, av);
  applyGuides(env, kid(cust, 'gdLst'));
  const out: GeomPath[] = [];
  for (const p of kids(kid(cust, 'pathLst'), 'path')) {
    const pw = num(p, 'w'), ph = num(p, 'h');
    const sx = pw ? w / pw : 1, sy = ph ? h / ph : 1;
    const V = (s: string | undefined) => (s === undefined ? 0 : s in env ? env[s] : Number(s) || 0);
    let d = '';
    let cx = 0, cy = 0;
    for (const c of kids(p)) {
      const pts = kids(c, 'pt').map((pt) => [V(attr(pt, 'x')) * sx, V(attr(pt, 'y')) * sy]);
      switch (c.local) {
        case 'moveTo': [cx, cy] = pts[0]; d += `M${f(cx)},${f(cy)}`; break;
        case 'lnTo': [cx, cy] = pts[0]; d += `L${f(cx)},${f(cy)}`; break;
        case 'cubicBezTo': d += `C${pts.map((q) => `${f(q[0])},${f(q[1])}`).join(' ')}`; [cx, cy] = pts[2]; break;
        case 'quadBezTo': d += `Q${pts.map((q) => `${f(q[0])},${f(q[1])}`).join(' ')}`; [cx, cy] = pts[1]; break;
        case 'arcTo': {
          const wR = V(attr(c, 'wR')) * sx, hR = V(attr(c, 'hR')) * sy;
          const st = ang(V(attr(c, 'stAng'))), sw = ang(V(attr(c, 'swAng')));
          const r = arc(cx, cy, wR, hR, st, sw);
          d += r.d; cx = r.x; cy = r.y; break;
        }
        case 'close': d += 'Z'; break;
      }
    }
    out.push({ d, fill: (attr(p, 'fill') as GeomPath['fill']) ?? 'norm', stroke: attr(p, 'stroke') !== '0' && attr(p, 'stroke') !== 'false' });
  }
  return out;
}

const f = (n: number) => (Math.round(n * 100) / 100).toString();

/** DrawingML arcTo: the arc starts at the current point, which lies on the ellipse at stAng. */
function arc(x0: number, y0: number, wR: number, hR: number, st: number, sw: number) {
  // Ellipse angle conversion: DrawingML angles are "visual" angles; convert to parametric.
  const param = (a: number) => Math.atan2(wR * Math.sin(a), hR * Math.cos(a));
  const t1 = param(st), t2 = param(st + sw);
  const cxE = x0 - wR * Math.cos(t1), cyE = y0 - hR * Math.sin(t1);
  const x = cxE + wR * Math.cos(t2), y = cyE + hR * Math.sin(t2);
  if (Math.abs(sw) >= 2 * Math.PI - 1e-6) {
    // full ellipse: split into two arcs
    const mx = cxE + wR * Math.cos(t1 + Math.PI), my = cyE + hR * Math.sin(t1 + Math.PI);
    const s = sw > 0 ? 1 : 0;
    return { d: `A${f(wR)},${f(hR)} 0 0 ${s} ${f(mx)},${f(my)}A${f(wR)},${f(hR)} 0 0 ${s} ${f(x0)},${f(y0)}`, x: x0, y: y0 };
  }
  const large = Math.abs(sw) > Math.PI ? 1 : 0;
  const sweep = sw > 0 ? 1 : 0;
  return { d: `A${f(wR)},${f(hR)} 0 ${large} ${sweep} ${f(x)},${f(y)}`, x, y };
}

// ---- preset geometry -------------------------------------------------------------------------

function adjOf(av: XNode | undefined, name: string, dflt: number) {
  for (const gd of kids(av, 'gd')) if (attr(gd, 'name') === name) { const m = (attr(gd, 'fmla') ?? '').match(/val\s+(-?\d+)/); if (m) return +m[1]; }
  return dflt;
}

const poly = (pts: number[][]) => 'M' + pts.map((p) => `${f(p[0])},${f(p[1])}`).join('L') + 'Z';

export function presetGeometry(prst: string, w: number, h: number, av?: XNode): GeomPath[] | undefined {
  const ss = Math.min(w, h);
  const a = (n: string, d: number) => adjOf(av, n, d);
  const P = (d: string, fill: GeomPath['fill'] = 'norm', stroke = true): GeomPath[] => [{ d, fill, stroke }];
  switch (prst) {
    case 'rect': case 'flowChartProcess': case 'textBox': return P(`M0,0H${f(w)}V${f(h)}H0Z`);
    case 'roundRect': case 'flowChartAlternateProcess': {
      const r = (ss * a('adj', 16667)) / 100000;
      return P(`M${f(r)},0H${f(w - r)}A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)}V${f(h - r)}A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${f(h)}H${f(r)}A${f(r)},${f(r)} 0 0 1 0,${f(h - r)}V${f(r)}A${f(r)},${f(r)} 0 0 1 ${f(r)},0Z`);
    }
    case 'round1Rect': { const r = (ss * a('adj', 16667)) / 100000; return P(`M0,0H${f(w - r)}A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)}V${f(h)}H0Z`); }
    case 'round2SameRect': { const r = (ss * a('adj1', 16667)) / 100000; return P(`M${f(r)},0H${f(w - r)}A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)}V${f(h)}H0V${f(r)}A${f(r)},${f(r)} 0 0 1 ${f(r)},0Z`); }
    case 'round2DiagRect': { const r = (ss * a('adj1', 16667)) / 100000; return P(`M${f(r)},0H${f(w)}V${f(h - r)}A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${f(h)}H0V${f(r)}A${f(r)},${f(r)} 0 0 1 ${f(r)},0Z`); }
    case 'snip1Rect': { const s = (ss * a('adj', 16667)) / 100000; return P(poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]])); }
    case 'snip2SameRect': { const s = (ss * a('adj1', 16667)) / 100000; return P(poly([[s, 0], [w - s, 0], [w, s], [w, h], [0, h], [0, s]])); }
    case 'snipRoundRect': { const s = (ss * a('adj2', 16667)) / 100000; return P(poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]])); }
    case 'ellipse': case 'flowChartConnector': return P(`M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 ${f(w)},${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}Z`);
    case 'triangle': case 'flowChartExtract': { const x = (w * a('adj', 50000)) / 100000; return P(poly([[x, 0], [w, h], [0, h]])); }
    case 'flowChartMerge': return P(poly([[0, 0], [w, 0], [w / 2, h]]));
    case 'rtTriangle': return P(poly([[0, 0], [w, h], [0, h]]));
    case 'diamond': case 'flowChartDecision': return P(poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]));
    case 'parallelogram': case 'flowChartInputOutput': { const x = prst === 'parallelogram' ? (ss * a('adj', 25000)) / 100000 : w / 5; return P(poly([[x, 0], [w, 0], [w - x, h], [0, h]])); }
    case 'trapezoid': case 'flowChartManualOperation': { const x = prst === 'trapezoid' ? (ss * a('adj', 25000)) / 100000 : w / 5; return prst === 'trapezoid' ? P(poly([[x, 0], [w - x, 0], [w, h], [0, h]])) : P(poly([[0, 0], [w, 0], [w - x, h], [x, h]])); }
    case 'pentagon': case 'homePlate': {
      if (prst === 'homePlate') { const x = w - (ss * a('adj', 50000)) / 100000; return P(poly([[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]])); }
      return P(poly([[w / 2, 0], [w, h * 0.382], [w * 0.809, h], [w * 0.191, h], [0, h * 0.382]]));
    }
    case 'chevron': { const x = (ss * a('adj', 50000)) / 100000; return P(poly([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]])); }
    case 'hexagon': { const x = (ss * a('adj', 25000)) / 100000; return P(poly([[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]])); }
    case 'octagon': { const x = (ss * a('adj', 29289)) / 100000; return P(poly([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]])); }
    case 'heptagon': return P(poly([[w / 2, 0], [w * 0.9, h * 0.2], [w, h * 0.62], [w * 0.72, h], [w * 0.28, h], [0, h * 0.62], [w * 0.1, h * 0.2]]));
    case 'decagon': case 'dodecagon': { const n = prst === 'decagon' ? 10 : 12; return P(poly(Array.from({ length: n }, (_, i) => [w / 2 + (w / 2) * Math.cos((i / n) * Math.PI * 2), h / 2 + (h / 2) * Math.sin((i / n) * Math.PI * 2)]))); }
    case 'plus': case 'flowChartSummingJunction': { const x = (ss * a('adj', 25000)) / 100000; return P(poly([[x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x], [0, x], [x, x]])); }
    case 'star4': case 'star5': case 'star6': case 'star7': case 'star8': case 'star10': case 'star12': case 'star16': case 'star24': case 'star32': {
      const n = +prst.slice(4);
      const inner = (a('adj', n === 5 ? 19098 : n === 4 ? 12500 : 37500) / 50000);
      const pts: number[][] = [];
      for (let i = 0; i < n * 2; i++) { const t = -Math.PI / 2 + (i * Math.PI) / n; const r = i % 2 ? inner : 1; pts.push([w / 2 + (w / 2) * r * Math.cos(t), h / 2 + (h / 2) * r * Math.sin(t)]); }
      return P(poly(pts));
    }
    case 'rightArrow': case 'leftArrow': case 'upArrow': case 'downArrow': {
      const a1 = a('adj1', 50000) / 100000, a2 = a('adj2', 50000) / 100000;
      const horiz = prst === 'rightArrow' || prst === 'leftArrow';
      const L = horiz ? w : h, T = horiz ? h : w;
      const head = Math.min(L, ss * a2), shaft = T * a1;
      let pts = [[0, (T - shaft) / 2], [L - head, (T - shaft) / 2], [L - head, 0], [L, T / 2], [L - head, T], [L - head, (T + shaft) / 2], [0, (T + shaft) / 2]];
      if (prst === 'leftArrow' || prst === 'upArrow') pts = pts.map(([x, y]) => [L - x, y]);
      if (!horiz) pts = pts.map(([x, y]) => [y, x]);
      return P(poly(pts));
    }
    case 'leftRightArrow': { const head = Math.min(w / 2, ss * a('adj2', 50000) / 100000), shaft = h * a('adj1', 50000) / 100000; return P(poly([[0, h / 2], [head, 0], [head, (h - shaft) / 2], [w - head, (h - shaft) / 2], [w - head, 0], [w, h / 2], [w - head, h], [w - head, (h + shaft) / 2], [head, (h + shaft) / 2], [head, h]])); }
    case 'notchedRightArrow': { const head = Math.min(w, ss * a('adj2', 50000) / 100000), shaft = h * a('adj1', 50000) / 100000; const n = (shaft / h) * head * 0.5; return P(poly([[0, (h - shaft) / 2], [w - head, (h - shaft) / 2], [w - head, 0], [w, h / 2], [w - head, h], [w - head, (h + shaft) / 2], [0, (h + shaft) / 2], [n, h / 2]])); }
    case 'flowChartTerminator': { const r = Math.min(h / 2, w / 2); return P(`M${f(r)},0H${f(w - r)}A${f(r)},${f(h / 2)} 0 0 1 ${f(w - r)},${f(h)}H${f(r)}A${f(r)},${f(h / 2)} 0 0 1 ${f(r)},0Z`); }
    case 'flowChartDocument': return P(`M0,0H${f(w)}V${f(h * 0.83)}C${f(w * 0.7)},${f(h * 0.7)} ${f(w * 0.35)},${f(h * 1.08)} 0,${f(h * 0.92)}Z`);
    case 'flowChartPredefinedProcess': return [{ d: `M0,0H${f(w)}V${f(h)}H0Z`, fill: 'norm', stroke: true }, { d: `M${f(w / 8)},0V${f(h)}M${f(w * 7 / 8)},0V${f(h)}`, fill: 'none', stroke: true }];
    case 'can': case 'flowChartMagneticDisk': { const ry = (ss * a('adj', 25000)) / 200000; return [{ d: `M0,${f(ry)}A${f(w / 2)},${f(ry)} 0 0 1 ${f(w)},${f(ry)}V${f(h - ry)}A${f(w / 2)},${f(ry)} 0 0 1 0,${f(h - ry)}Z`, fill: 'norm', stroke: true }, { d: `M0,${f(ry)}A${f(w / 2)},${f(ry)} 0 0 0 ${f(w)},${f(ry)}`, fill: 'none', stroke: true }]; }
    case 'cube': { const d = (ss * a('adj', 25000)) / 100000; return [{ d: poly([[0, d], [d, 0], [w, 0], [w, h - d], [w - d, h], [0, h]]), fill: 'norm', stroke: true }, { d: poly([[0, d], [d, 0], [w, 0], [w - d, d]]), fill: 'lighten', stroke: true }, { d: poly([[w - d, d], [w, 0], [w, h - d], [w - d, h]]), fill: 'darken', stroke: true }, { d: `M0,${f(d)}H${f(w - d)}V${f(h)}`, fill: 'none', stroke: true }]; }
    case 'donut': { const t = (ss * a('adj', 25000)) / 100000; return P(`M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 ${f(w)},${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}ZM${f(t)},${f(h / 2)}A${f(w / 2 - t)},${f(h / 2 - t)} 0 1 0 ${f(w - t)},${f(h / 2)}A${f(w / 2 - t)},${f(h / 2 - t)} 0 1 0 ${f(t)},${f(h / 2)}Z`); }
    case 'blockArc': {
      // A thick arc band from adj1 to adj2 (clockwise), adj3 = thickness as a fraction of the short side.
      const st = ang(a('adj1', 10800000)), en = ang(a('adj2', 0));
      const sw = ((en - st) % (2 * Math.PI) + 2 * Math.PI) % (2 * Math.PI) || 2 * Math.PI;
      const t = (ss * Math.min(Math.max(a('adj3', 25000), 0), 50000)) / 100000;
      const rx = w / 2, ry = h / 2, ix = Math.max(rx - t, 0), iy = Math.max(ry - t, 0);
      const at = (r1: number, r2: number, th: number) => `${f(w / 2 + r1 * Math.cos(th))},${f(h / 2 + r2 * Math.sin(th))}`;
      const large = sw > Math.PI ? 1 : 0;
      return P(`M${at(rx, ry, st)}A${f(rx)},${f(ry)} 0 ${large} 1 ${at(rx, ry, st + sw)}L${at(ix, iy, st + sw)}A${f(ix)},${f(iy)} 0 ${large} 0 ${at(ix, iy, st)}Z`);
    }
    case 'smileyFace': {
      const m = (h * a('adj', 4653)) / 100000;   // mouth curvature (negative = frown)
      const ex = w * 0.135, ey = h * 0.0625;
      const eye = (cx: number) => `M${f(cx - ex / 2)},${f(h * 0.37)}A${f(ex / 2)},${f(ey)} 0 1 1 ${f(cx + ex / 2)},${f(h * 0.37)}A${f(ex / 2)},${f(ey)} 0 1 1 ${f(cx - ex / 2)},${f(h * 0.37)}Z`;
      return [
        { d: `M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 ${f(w)},${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}Z`, fill: 'norm', stroke: true },
        { d: eye(w * 0.34) + eye(w * 0.66), fill: 'darken', stroke: true },
        { d: `M${f(w * 0.225)},${f(h * 0.765 - m)}Q${f(w / 2)},${f(h * 0.765 + 3 * m)} ${f(w * 0.775)},${f(h * 0.765 - m)}`, fill: 'none', stroke: true },
      ];
    }
    case 'pie': case 'arc': case 'chord': {
      const st = ang(a('adj1', prst === 'arc' ? 16200000 : 0)), en = ang(a('adj2', prst === 'arc' ? 0 : 16200000));
      const sw = ((en - st) % (2 * Math.PI) + 2 * Math.PI) % (2 * Math.PI);
      const pt = (t: number) => [w / 2 + (w / 2) * Math.cos(t), h / 2 + (h / 2) * Math.sin(t)];
      const [x1, y1] = pt(st), [x2, y2] = pt(st + sw);
      const arcD = `A${f(w / 2)},${f(h / 2)} 0 ${sw > Math.PI ? 1 : 0} 1 ${f(x2)},${f(y2)}`;
      if (prst === 'arc') return [{ d: `M${f(x1)},${f(y1)}${arcD}`, fill: 'none', stroke: true }];
      if (prst === 'chord') return P(`M${f(x1)},${f(y1)}${arcD}Z`);
      return P(`M${f(w / 2)},${f(h / 2)}L${f(x1)},${f(y1)}${arcD}Z`);
    }
    case 'frame': { const t = (ss * a('adj1', 12500)) / 100000; return P(`M0,0H${f(w)}V${f(h)}H0ZM${f(t)},${f(t)}V${f(h - t)}H${f(w - t)}V${f(t)}Z`); }
    case 'halfFrame': { const t = (ss * a('adj1', 33333)) / 100000; return P(poly([[0, 0], [w, 0], [w - t, t], [t, t], [t, h - t], [0, h]])); }
    case 'corner': { const t = (ss * a('adj1', 50000)) / 100000; return P(poly([[0, 0], [t, 0], [t, h - t], [w, h - t], [w, h], [0, h]])); }
    case 'plaque': { const r = (ss * a('adj', 16667)) / 100000; return P(`M${f(r)},0H${f(w - r)}A${f(r)},${f(r)} 0 0 0 ${f(w)},${f(r)}V${f(h - r)}A${f(r)},${f(r)} 0 0 0 ${f(w - r)},${f(h)}H${f(r)}A${f(r)},${f(r)} 0 0 0 0,${f(h - r)}V${f(r)}A${f(r)},${f(r)} 0 0 0 ${f(r)},0Z`); }
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': {
      const tx = w / 2 + (w * a('adj1', -20833)) / 100000, ty = h / 2 + (h * a('adj2', 62500)) / 100000;
      if (prst === 'wedgeEllipseCallout') return P(`M${f(w * 0.4)},${f(h * 0.98)}L${f(tx)},${f(ty)}L${f(w * 0.6)},${f(h * 0.98)}A${f(w / 2)},${f(h / 2)} 0 1 0 ${f(w * 0.4)},${f(h * 0.98)}Z`);
      const r = prst === 'wedgeRoundRectCallout' ? ss * 0.16667 : 0;
      return P(`M${f(r)},0H${f(w - r)}${r ? `A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)}` : ''}V${f(h - r)}${r ? `A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${f(h)}` : ''}H${f(w * 0.58)}L${f(tx)},${f(ty)}L${f(w * 0.42)},${f(h)}H${f(r)}${r ? `A${f(r)},${f(r)} 0 0 1 0,${f(h - r)}` : ''}V${f(r)}${r ? `A${f(r)},${f(r)} 0 0 1 ${f(r)},0` : ''}Z`);
    }
    case 'cloud': case 'cloudCallout': {
      // Approximation: a lobed outline built from ellipse arcs.
      const lobes = 9; const pts: string[] = [];
      for (let i = 0; i <= lobes; i++) { const t = (i / lobes) * Math.PI * 2; pts.push(`${f(w / 2 + (w / 2.2) * Math.cos(t))},${f(h / 2 + (h / 2.2) * Math.sin(t))}`); }
      let d = `M${pts[0]}`; for (let i = 1; i < pts.length; i++) d += `A${f(w / 6)},${f(h / 6)} 0 0 1 ${pts[i]}`;
      return P(d + 'Z');
    }
    case 'heart': return P(`M${f(w / 2)},${f(h / 4)}C${f(w / 2)},0 0,0 0,${f(h / 4)}C0,${f(h / 2)} ${f(w / 2)},${f(h * 0.75)} ${f(w / 2)},${f(h)}C${f(w / 2)},${f(h * 0.75)} ${f(w)},${f(h / 2)} ${f(w)},${f(h / 4)}C${f(w)},0 ${f(w / 2)},0 ${f(w / 2)},${f(h / 4)}Z`);
    case 'line': case 'straightConnector1': return [{ d: `M0,0L${f(w)},${f(h)}`, fill: 'none', stroke: true }];
    case 'bentConnector2': return [{ d: `M0,0H${f(w)}V${f(h)}`, fill: 'none', stroke: true }];
    case 'bentConnector3': { const x = (w * a('adj1', 50000)) / 100000; return [{ d: `M0,0H${f(x)}V${f(h)}H${f(w)}`, fill: 'none', stroke: true }]; }
    case 'bentConnector4': case 'bentConnector5': return [{ d: `M0,0H${f(w / 2)}V${f(h)}H${f(w)}`, fill: 'none', stroke: true }];
    case 'curvedConnector2': case 'curvedConnector3': case 'curvedConnector4': case 'curvedConnector5': return [{ d: `M0,0C${f(w / 2)},0 ${f(w / 2)},${f(h)} ${f(w)},${f(h)}`, fill: 'none', stroke: true }];
    case 'leftBracket': return [{ d: `M${f(w)},0Q0,0 0,${f(h / 8)}V${f(h * 7 / 8)}Q0,${f(h)} ${f(w)},${f(h)}`, fill: 'none', stroke: true }];
    case 'rightBracket': return [{ d: `M0,0Q${f(w)},0 ${f(w)},${f(h / 8)}V${f(h * 7 / 8)}Q${f(w)},${f(h)} 0,${f(h)}`, fill: 'none', stroke: true }];
    case 'leftBrace': return [{ d: `M${f(w)},0Q${f(w / 2)},0 ${f(w / 2)},${f(h / 4)}V${f(h * 0.45)}Q${f(w / 2)},${f(h / 2)} 0,${f(h / 2)}Q${f(w / 2)},${f(h / 2)} ${f(w / 2)},${f(h * 0.55)}V${f(h * 3 / 4)}Q${f(w / 2)},${f(h)} ${f(w)},${f(h)}`, fill: 'none', stroke: true }];
    case 'rightBrace': return [{ d: `M0,0Q${f(w / 2)},0 ${f(w / 2)},${f(h / 4)}V${f(h * 0.45)}Q${f(w / 2)},${f(h / 2)} ${f(w)},${f(h / 2)}Q${f(w / 2)},${f(h / 2)} ${f(w / 2)},${f(h * 0.55)}V${f(h * 3 / 4)}Q${f(w / 2)},${f(h)} 0,${f(h)}`, fill: 'none', stroke: true }];
    case 'bracketPair': return [{ d: `M${f(w * 0.1)},0Q0,0 0,${f(h * 0.1)}V${f(h * 0.9)}Q0,${f(h)} ${f(w * 0.1)},${f(h)}M${f(w * 0.9)},0Q${f(w)},0 ${f(w)},${f(h * 0.1)}V${f(h * 0.9)}Q${f(w)},${f(h)} ${f(w * 0.9)},${f(h)}`, fill: 'none', stroke: true }];
    case 'teardrop': return P(`M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 0 1 ${f(w / 2)},0H${f(w)}V${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}Z`);
    case 'moon': return P(`M${f(w)},0A${f(w)},${f(h / 2)} 0 0 0 ${f(w)},${f(h)}A${f(w / 2)},${f(h / 2)} 0 0 1 ${f(w)},0Z`);
    case 'flowChartOnlineStorage': return P(`M${f(w / 6)},0H${f(w)}A${f(w / 6)},${f(h / 2)} 0 0 0 ${f(w)},${f(h)}H${f(w / 6)}A${f(w / 6)},${f(h / 2)} 0 0 1 ${f(w / 6)},0Z`);
    case 'flowChartDelay': return P(`M0,0H${f(w / 2)}A${f(w / 2)},${f(h / 2)} 0 0 1 ${f(w / 2)},${f(h)}H0Z`);
    case 'flowChartPunchedCard': return P(poly([[w / 5, 0], [w, 0], [w, h], [0, h], [0, h / 5]]));
    case 'flowChartManualInput': return P(poly([[0, h / 5], [w, 0], [w, h], [0, h]]));
    case 'flowChartPreparation': return P(poly([[w / 5, 0], [w * 4 / 5, 0], [w, h / 2], [w * 4 / 5, h], [w / 5, h], [0, h / 2]]));
    case 'flowChartOffpageConnector': return P(poly([[0, 0], [w, 0], [w, h * 0.8], [w / 2, h], [0, h * 0.8]]));
    case 'flowChartSort': return [{ d: poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]), fill: 'norm', stroke: true }, { d: `M0,${f(h / 2)}H${f(w)}`, fill: 'none', stroke: true }];
    case 'flowChartCollate': return P(`M0,0H${f(w)}L0,${f(h)}H${f(w)}Z`);
    case 'flowChartOr': return [{ d: `M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 ${f(w)},${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}Z`, fill: 'norm', stroke: true }, { d: `M${f(w / 2)},0V${f(h)}M0,${f(h / 2)}H${f(w)}`, fill: 'none', stroke: true }];
    case 'mathPlus': { const t = ss * 0.235; return P(poly([[w / 2 - t / 2, h * 0.12], [w / 2 + t / 2, h * 0.12], [w / 2 + t / 2, h / 2 - t / 2], [w * 0.88, h / 2 - t / 2], [w * 0.88, h / 2 + t / 2], [w / 2 + t / 2, h / 2 + t / 2], [w / 2 + t / 2, h * 0.88], [w / 2 - t / 2, h * 0.88], [w / 2 - t / 2, h / 2 + t / 2], [w * 0.12, h / 2 + t / 2], [w * 0.12, h / 2 - t / 2], [w / 2 - t / 2, h / 2 - t / 2]])); }
    case 'mathMinus': { const t = h * 0.235; return P(poly([[w * 0.12, h / 2 - t / 2], [w * 0.88, h / 2 - t / 2], [w * 0.88, h / 2 + t / 2], [w * 0.12, h / 2 + t / 2]])); }
    case 'ribbon2': case 'ribbon': return P(poly([[0, h * 0.2], [w * 0.2, h * 0.2], [w * 0.2, 0], [w * 0.8, 0], [w * 0.8, h * 0.2], [w, h * 0.2], [w * 0.9, h * 0.55], [w, h * 0.9], [w * 0.8, h * 0.9], [w * 0.8, h * 0.7], [w * 0.2, h * 0.7], [w * 0.2, h * 0.9], [0, h * 0.9], [w * 0.1, h * 0.55]]));
    case 'wave': case 'doubleWave': return P(`M0,${f(h * 0.12)}C${f(w * 0.33)},${f(-h * 0.1)} ${f(w * 0.66)},${f(h * 0.35)} ${f(w)},${f(h * 0.12)}V${f(h * 0.88)}C${f(w * 0.66)},${f(h * 1.1)} ${f(w * 0.33)},${f(h * 0.65)} 0,${f(h * 0.88)}Z`);
    case 'sun': return P(poly(Array.from({ length: 32 }, (_, i) => { const t = (i / 32) * Math.PI * 2; const r = i % 2 ? 0.32 : 0.5; return [w / 2 + w * r * Math.cos(t), h / 2 + h * r * Math.sin(t)]; })));
    case 'lightningBolt': return P(poly([[w * 0.39, 0], [w * 0.62, h * 0.32], [w * 0.52, h * 0.37], [w * 0.8, h * 0.62], [w * 0.7, h * 0.67], [w, h], [w * 0.47, h * 0.72], [w * 0.57, h * 0.67], [w * 0.2, h * 0.43], [w * 0.32, h * 0.38], [0, h * 0.16]]));
    case 'foldedCorner': { const d = (ss * a('adj', 16667)) / 100000; return [{ d: poly([[0, 0], [w, 0], [w, h - d], [w - d, h], [0, h]]), fill: 'norm', stroke: true }, { d: poly([[w - d, h], [w - d * 0.8, h - d * 0.8], [w, h - d]]), fill: 'darken', stroke: true }]; }
    case 'bevel': { const d = (ss * a('adj', 12500)) / 100000; return [{ d: `M0,0H${f(w)}V${f(h)}H0Z`, fill: 'norm', stroke: true }, { d: `M${f(d)},${f(d)}H${f(w - d)}V${f(h - d)}H${f(d)}Z`, fill: 'lightenLess', stroke: true }]; }
    case 'noSmoking': case 'blockArcLess': return P(`M0,${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 ${f(w)},${f(h / 2)}A${f(w / 2)},${f(h / 2)} 0 1 1 0,${f(h / 2)}Z`);
    default: return undefined;
  }
}

export function geometryFor(spPr: XNode | undefined, w: number, h: number): { paths: GeomPath[]; unknown?: string } {
  const cust = kid(spPr, 'custGeom');
  if (cust) return { paths: customGeometry(cust, w, h) };
  const prst = kid(spPr, 'prstGeom');
  const name = attr(prst, 'prst') ?? 'rect';
  const p = presetGeometry(name, w, h, kid(prst, 'avLst'));
  if (p) return { paths: p };
  return { paths: presetGeometry('rect', w, h)!, unknown: name };
}
