// Adapter registry. Adapters register lazily (metadata + loader), so the core bundle contains no
// rendering engines; PDF.js, docx-preview etc. are only downloaded when such a file is opened.
import { FIDELITY_RANK, type AdapterRegistration, type Fidelity, type FormatId, type RenderAdapter } from './types';

export class AdapterRegistry {
  private regs: AdapterRegistration[] = [];
  private loaded = new Map<string, Promise<RenderAdapter>>();

  register(reg: AdapterRegistration | RenderAdapter): this {
    const r: AdapterRegistration = 'load' in reg ? reg : { ...reg, load: async () => reg };
    this.regs = this.regs.filter((x) => x.id !== r.id).concat(r);
    this.loaded.delete(r.id);
    return this;
  }

  unregister(id: string): this { this.regs = this.regs.filter((r) => r.id !== id); this.loaded.delete(id); return this; }

  list(): readonly AdapterRegistration[] { return this.regs; }

  /** Formats with at least one adapter. '*' adapters (catch-all fallbacks) are excluded. */
  formats(): FormatId[] { return [...new Set(this.regs.flatMap((r) => r.formats).filter((f) => f !== '*'))]; }

  /** Candidates for a format, best first: exact-format adapters by fidelity then priority, followed
   *  by catch-all ('*') adapters. */
  candidates(format: FormatId, opts: { prefer?: string; minFidelity?: Fidelity } = {}): AdapterRegistration[] {
    const min = FIDELITY_RANK[opts.minFidelity ?? 'text'];
    const score = (r: AdapterRegistration) => FIDELITY_RANK[r.fidelity] * 1000 + (r.priority ?? 0);
    const exact = this.regs.filter((r) => r.formats.includes(format)).sort((a, b) => score(b) - score(a));
    const wild = this.regs.filter((r) => r.formats.includes('*') && !r.formats.includes(format)).sort((a, b) => score(b) - score(a));
    let list = [...exact, ...wild].filter((r) => FIDELITY_RANK[r.fidelity] >= min);
    if (opts.prefer) {
      const p = list.find((r) => r.id === opts.prefer) ?? this.regs.find((r) => r.id === opts.prefer);
      if (p) list = [p, ...list.filter((r) => r !== p)];
    }
    return list;
  }

  load(reg: AdapterRegistration): Promise<RenderAdapter> {
    let p = this.loaded.get(reg.id);
    if (!p) {
      p = reg.load().then((m) => ('default' in m && !('render' in m) ? m.default : m) as RenderAdapter);
      p.catch(() => this.loaded.delete(reg.id));
      this.loaded.set(reg.id, p);
    }
    return p;
  }
}
