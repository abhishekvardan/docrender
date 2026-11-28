// Presentation mode: full-screen slide show with slide transitions, click-driven build
// animations, keyboard/pointer navigation and auto-advance timings.
import type { SlideInfo } from './index';
import { effectKeyframes, transitionKeyframes, type Effect } from './anim';

export class SlideShow {
  private overlay: HTMLDivElement;
  private stage: HTMLDivElement;
  private current?: HTMLElement;
  private slide = 0;
  private step = 0;
  private timer?: ReturnType<typeof setTimeout>;
  private onKey = (e: KeyboardEvent) => {
    if (['ArrowRight', 'PageDown', ' ', 'Enter', 'n'].includes(e.key)) { e.preventDefault(); this.next(); }
    else if (['ArrowLeft', 'PageUp', 'Backspace', 'p'].includes(e.key)) { e.preventDefault(); this.prev(); }
    else if (e.key === 'Home') this.go(0);
    else if (e.key === 'End') this.go(this.infos.length - 1);
    else if (e.key === 'Escape') this.close();
  };
  private onResize = () => this.fit();

  constructor(private infos: SlideInfo[], private size: { w: number; h: number }, private render: (i: SlideInfo) => HTMLElement, start: number, private onExit: (i: number) => void) {
    this.overlay = document.createElement('div');
    this.overlay.className = 'dr-show';
    this.overlay.tabIndex = 0;
    this.overlay.setAttribute('role', 'dialog');
    this.overlay.setAttribute('aria-label', 'Slide show — arrows to navigate, Esc to exit');
    this.stage = document.createElement('div');
    this.stage.className = 'dr-show-stage';
    this.overlay.append(this.stage);
    this.overlay.addEventListener('click', (e) => { if ((e.target as HTMLElement).closest('a,video,audio')) return; this.next(); });
    document.body.append(this.overlay);
    document.addEventListener('keydown', this.onKey);
    window.addEventListener('resize', this.onResize);
    this.overlay.requestFullscreen?.().catch(() => {});
    this.overlay.focus();
    this.go(start, false);
  }

  private fit() {
    const s = Math.min(window.innerWidth / this.size.w, window.innerHeight / this.size.h);
    this.stage.style.width = `${this.size.w}px`;
    this.stage.style.height = `${this.size.h}px`;
    this.stage.style.transform = `translate(-50%,-50%) scale(${s})`;
  }

  private shape(el: HTMLElement, spid: string) {
    return el.querySelector<HTMLElement>(`[data-layer="slide"][data-spid="${spid}"], [data-layer="slide"] [data-spid="${spid}"]`);
  }

  private targets(el: HTMLElement, e: Effect): HTMLElement[] {
    const sp = this.shape(el, e.spid);
    if (!sp) return [];
    if (e.para) return Array.from(sp.querySelectorAll<HTMLElement>('.dr-p')).filter((p) => { const i = Number(p.dataset.para); return i >= e.para![0] && i <= e.para![1]; });
    return [sp];
  }

  go(i: number, animate = true, showAll = false) {
    if (i < 0 || i >= this.infos.length) return;
    clearTimeout(this.timer);
    const info = this.infos[i];
    const next = this.render(info);
    next.classList.add('dr-show-slide');
    // initial build state
    for (const key of info.timing.initiallyHidden) {
      const [spid, para] = key.split(':');
      const sp = this.shape(next, spid);
      if (!sp) continue;
      const tg = para !== undefined ? sp.querySelector<HTMLElement>(`.dr-p[data-para="${para}"]`) : sp;
      if (tg) tg.style.visibility = showAll ? '' : 'hidden';
    }
    const prev = this.current;
    this.stage.append(next);
    this.fit();
    const tr = info.transition;
    if (animate && tr && tr.type !== 'cut' && typeof next.animate === 'function') {
      const k = transitionKeyframes(tr);
      next.animate(k.incoming, { duration: tr.dur, easing: 'ease-in-out' });
      if (k.outgoing && prev) prev.animate(k.outgoing, { duration: tr.dur, easing: 'ease-in-out', fill: 'forwards' });
      setTimeout(() => prev?.remove(), tr.dur);
    } else prev?.remove();
    this.current = next;
    this.slide = i;
    this.step = showAll ? info.timing.steps.length : 0;
    // Steps whose first effect is with/after previous start automatically on slide entry.
    while (!showAll && this.step < info.timing.steps.length && info.timing.steps[this.step][0]?.trigger !== 'click') this.playStep();
    this.scheduleAdvance();
  }

  private scheduleAdvance() {
    const tr = this.infos[this.slide].transition;
    if (tr?.advanceAfter !== undefined && this.step >= this.infos[this.slide].timing.steps.length) this.timer = setTimeout(() => this.next(), tr.advanceAfter);
  }

  private playStep() {
    const steps = this.infos[this.slide].timing.steps;
    const effects = steps[this.step++];
    if (!effects || !this.current) return;
    let t = 0;
    let prevEnd = 0;
    for (const e of effects) {
      const start = e.trigger === 'after' ? prevEnd + e.delay : t + e.delay;
      const { keyframes } = effectKeyframes(e);
      for (const tg of this.targets(this.current, e)) {
        setTimeout(() => {
          if (e.cls === 'entr') tg.style.visibility = '';
          const a = typeof tg.animate === 'function' ? tg.animate(keyframes, { duration: e.dur, easing: 'ease-out', fill: e.cls === 'exit' ? 'forwards' : 'none' }) : undefined;
          if (e.cls === 'exit') a ? (a.onfinish = () => { tg.style.visibility = 'hidden'; }) : (tg.style.visibility = 'hidden');
        }, start);
      }
      t = start;
      prevEnd = start + e.dur;
    }
  }

  next() {
    const steps = this.infos[this.slide].timing.steps;
    if (this.step < steps.length) { this.playStep(); while (this.step < steps.length && steps[this.step][0]?.trigger !== 'click') this.playStep(); this.scheduleAdvance(); return; }
    if (this.slide < this.infos.length - 1) this.go(this.slide + 1);
    else this.close();
  }

  prev() { if (this.slide > 0) this.go(this.slide - 1, false, true); }

  close() {
    clearTimeout(this.timer);
    document.removeEventListener('keydown', this.onKey);
    window.removeEventListener('resize', this.onResize);
    if (document.fullscreenElement === this.overlay) document.exitFullscreen?.().catch(() => {});
    this.overlay.remove();
    this.onExit(this.slide);
  }
}
