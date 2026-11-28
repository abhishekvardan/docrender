// PresentationML timing (p:timing) and transitions (p:transition) → a compact build model that
// the slide show plays with the Web Animations API.
import { kid, kids, attr, descendants, type XNode } from '../../core/xml';

export interface Effect {
  spid: string;
  /** Paragraph range for text builds (by paragraph). */
  para?: [number, number];
  cls: 'entr' | 'exit' | 'emph' | 'path' | 'other';
  preset: number;
  subtype: number;
  /** ms */
  delay: number;
  dur: number;
  /** with previous / after previous within a click */
  trigger: 'click' | 'with' | 'after';
}

export interface SlideTiming {
  /** Each step is one click; effects inside play by their trigger/delay. */
  steps: Effect[][];
  /** Shapes hidden at slide start (have an entrance effect). */
  initiallyHidden: Set<string>;
}

export interface Transition { type: string; dir?: string; dur: number; advanceAfter?: number; advanceOnClick: boolean }

const ms = (v: string | undefined, d = 0) => (v === undefined || v === 'indefinite' ? d : Number(v) || d);

export function parseTiming(slide: XNode): SlideTiming {
  const timing = kid(slide, 'timing');
  const out: SlideTiming = { steps: [], initiallyHidden: new Set() };
  if (!timing) return out;
  const mainSeq = descendants(timing, 'cTn').find((c) => attr(c, 'nodeType') === 'mainSeq');
  if (!mainSeq) return out;
  const clicks = kids(kid(mainSeq, 'childTnLst'), 'par');
  for (const click of clicks) {
    const step: Effect[] = [];
    for (const cTn of descendants(click, 'cTn')) {
      const cls = attr(cTn, 'presetClass');
      if (!cls) continue;
      const tgt = descendants(cTn, 'spTgt')[0];
      const spid = attr(tgt, 'spid');
      if (!spid) continue;
      const pRg = descendants(tgt, 'pRg')[0];
      // Duration: longest child behaviour
      const durs = descendants(cTn, 'cTn').map((c) => ms(attr(c, 'dur'), 0)).filter((d) => d > 0);
      const nodeType = attr(cTn, 'nodeType') ?? 'clickEffect';
      const delay = ms(attr(kid(kid(cTn, 'stCondLst'), 'cond'), 'delay'), 0);
      const e: Effect = {
        spid, cls: (['entr', 'exit', 'emph', 'path'].includes(cls) ? cls : 'other') as Effect['cls'],
        preset: Number(attr(cTn, 'presetID') ?? 0), subtype: Number(attr(cTn, 'presetSubtype') ?? 0),
        delay, dur: Math.max(...durs, 500),
        trigger: nodeType === 'withEffect' ? 'with' : nodeType === 'afterEffect' ? 'after' : 'click',
        para: pRg ? [Number(attr(pRg, 'st')), Number(attr(pRg, 'end'))] : undefined,
      };
      step.push(e);
      if (e.cls === 'entr') out.initiallyHidden.add(e.para ? `${spid}:${e.para[0]}` : spid);
    }
    if (step.length) out.steps.push(step);
  }
  return out;
}

export function parseTransition(slide: XNode): Transition | undefined {
  let t = kid(slide, 'transition');
  if (!t) {
    const alt = kid(slide, 'AlternateContent');
    t = kid(kid(alt, 'Choice'), 'transition') ?? kid(kid(alt, 'Fallback'), 'transition');
  }
  if (!t) return undefined;
  const effect = kids(t).find((k) => !['sndAc', 'extLst'].includes(k.local));
  const spd = attr(t, 'spd') ?? 'fast';
  const dur = ms(attr(t, 'dur') ?? attr(t, 'p14:dur'), spd === 'slow' ? 1000 : spd === 'med' ? 750 : 500);
  return {
    type: effect?.local ?? 'cut',
    dir: attr(effect, 'dir'),
    dur,
    advanceAfter: attr(t, 'advTm') ? Number(attr(t, 'advTm')) : undefined,
    advanceOnClick: attr(t, 'advClick') !== '0',
  };
}

/** Keyframes for an effect (entrance/exit/emphasis), keyed by PowerPoint preset ids. */
export function effectKeyframes(e: Effect): { keyframes: Keyframe[]; approximate: boolean } {
  const dirMap: Record<number, [number, number]> = { 1: [0, -1], 2: [1, 0], 4: [0, 1], 8: [-1, 0], 3: [1, -1], 6: [1, 1], 9: [-1, -1], 12: [-1, 1] };
  const [dx, dy] = dirMap[e.subtype] ?? [0, 1];
  let k: Keyframe[];
  let approximate = false;
  if (e.cls === 'emph') {
    switch (e.preset) {
      case 6: k = [{ transform: 'scale(1)' }, { transform: 'scale(1.5)' }]; break; // grow/shrink
      case 8: k = [{ transform: 'rotate(0)' }, { transform: 'rotate(360deg)' }]; break; // spin
      case 26: k = [{ transform: 'scale(1)' }, { transform: 'scale(1.1)' }, { transform: 'scale(1)' }]; break; // pulse
      default: k = [{ opacity: 1 }, { opacity: 0.4 }, { opacity: 1 }]; approximate = true;
    }
    return { keyframes: k, approximate };
  }
  switch (e.preset) {
    case 1: k = [{ opacity: 0 }, { opacity: 0, offset: 0.999 }, { opacity: 1 }]; break; // appear
    case 10: case 9: k = [{ opacity: 0 }, { opacity: 1 }]; break; // fade, dissolve
    case 2: case 12: k = [{ transform: `translate(${dx * 100}vw, ${dy * 100}vh)` }, { transform: 'translate(0,0)' }]; break; // fly in / peek in
    case 22: { // wipe
      const from = e.subtype === 8 ? 'inset(0 100% 0 0)' : e.subtype === 2 ? 'inset(0 0 0 100%)' : e.subtype === 1 ? 'inset(0 0 100% 0)' : 'inset(100% 0 0 0)';
      k = [{ clipPath: from }, { clipPath: 'inset(0 0 0 0)' }]; break;
    }
    case 16: k = [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }]; break; // split
    case 6: case 21: k = [{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }]; break; // circle / wheel
    case 8: k = [{ clipPath: 'polygon(50% 50%,50% 50%,50% 50%,50% 50%)' }, { clipPath: 'polygon(50% -50%,150% 50%,50% 150%,-50% 50%)' }]; break; // diamond
    case 4: k = [{ clipPath: 'inset(50% 50% 50% 50%)' }, { clipPath: 'inset(0 0 0 0)' }]; break; // box
    case 23: case 53: k = [{ transform: 'scale(0)', opacity: 0 }, { transform: 'scale(1)', opacity: 1 }]; break; // zoom / grow & turn
    case 17: k = [{ transform: 'scaleX(0)' }, { transform: 'scaleX(1)' }]; break; // stretch
    case 26: k = [{ transform: 'translateY(-60%)', opacity: 0 }, { transform: 'translateY(0)', opacity: 1, offset: 0.6 }, { transform: 'translateY(-12%)', offset: 0.8 }, { transform: 'translateY(0)' }]; break; // bounce
    case 42: case 47: case 37: k = [{ transform: `translateY(${e.preset === 47 ? -20 : 20}%)`, opacity: 0 }, { transform: 'translateY(0)', opacity: 1 }]; break; // ascend/descend/rise up
    default: k = [{ opacity: 0 }, { opacity: 1 }]; approximate = true;
  }
  if (e.cls === 'exit') k = k.slice().reverse().map((f, i, arr) => ({ ...f, offset: f.offset !== undefined ? 1 - (f.offset as number) : i / Math.max(1, arr.length - 1) }));
  return { keyframes: k, approximate };
}

export function transitionKeyframes(t: Transition): { incoming: Keyframe[]; outgoing?: Keyframe[] } {
  const d = t.dir ?? 'l';
  const vec: Record<string, string> = { l: '100%,0', r: '-100%,0', u: '0,100%', d: '0,-100%', lu: '100%,100%', ru: '-100%,100%', ld: '100%,-100%', rd: '-100%,-100%' };
  switch (t.type) {
    case 'fade': case 'dissolve': return { incoming: [{ opacity: 0 }, { opacity: 1 }] };
    case 'push': return { incoming: [{ transform: `translate(${vec[d] ?? vec.l})` }, { transform: 'translate(0,0)' }], outgoing: [{ transform: 'translate(0,0)' }, { transform: `translate(${(vec[d] ?? vec.l).split(',').map((v) => (v.startsWith('-') ? v.slice(1) : v === '0' ? '0' : `-${v}`)).join(',')})` }] };
    case 'cover': case 'pull': return { incoming: [{ transform: `translate(${vec[d] ?? vec.l})` }, { transform: 'translate(0,0)' }] };
    case 'wipe': return { incoming: [{ clipPath: d === 'r' ? 'inset(0 100% 0 0)' : d === 'u' ? 'inset(100% 0 0 0)' : d === 'd' ? 'inset(0 0 100% 0)' : 'inset(0 0 0 100%)' }, { clipPath: 'inset(0 0 0 0)' }] };
    case 'split': return { incoming: [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }] };
    case 'circle': case 'zoom': return t.type === 'zoom' ? { incoming: [{ transform: 'scale(0.3)', opacity: 0 }, { transform: 'scale(1)', opacity: 1 }] } : { incoming: [{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }] };
    case 'cut': return { incoming: [{ opacity: 1 }, { opacity: 1 }] };
    default: return { incoming: [{ opacity: 0 }, { opacity: 1 }] }; // morph, vortex, etc. → crossfade
  }
}
