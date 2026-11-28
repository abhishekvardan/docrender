// Office font names → CSS font stacks. Metric-compatible open fonts (Carlito for Calibri,
// Caladea for Cambria, Liberation/Croscore for Arial/Times/Courier) keep line breaks and
// pagination close to Office when the proprietary fonts are not installed.
const SUBSTITUTES: Record<string, string> = {
  calibri: 'Carlito', 'calibri light': 'Carlito', cambria: 'Caladea', 'cambria math': 'Caladea',
  arial: 'Arimo, "Liberation Sans", Helvetica', helvetica: 'Arimo, "Liberation Sans", Arial',
  'times new roman': 'Tinos, "Liberation Serif", Times', times: 'Tinos, "Liberation Serif"',
  'courier new': 'Cousine, "Liberation Mono", Courier', courier: 'Cousine, "Liberation Mono"',
  georgia: 'Gelasio', 'segoe ui': '"Segoe UI Variable", Selawik, "Open Sans"', consolas: 'Inconsolata, "DejaVu Sans Mono"',
  'century gothic': '"URW Gothic", "TeX Gyre Adventor"', 'gill sans mt': '"Gill Sans", "Gillius ADF"', verdana: '"DejaVu Sans"', tahoma: '"DejaVu Sans"',
  'ms gothic': '"Noto Sans JP", "Noto Sans CJK JP"', 'ms mincho': '"Noto Serif JP"', 'yu gothic': '"Noto Sans JP"', meiryo: '"Noto Sans JP"',
  'microsoft yahei': '"Noto Sans SC", "Noto Sans CJK SC"', simsun: '"Noto Serif SC"', 'malgun gothic': '"Noto Sans KR"',
};

export function cssFont(name: string | undefined, fallbackGeneric?: string): string {
  if (!name) return fallbackGeneric ?? 'sans-serif';
  const n = name.replace(/["']/g, '').trim();
  const alt = SUBSTITUTES[n.toLowerCase()];
  const generic = fallbackGeneric ?? (/mono|courier|consol|code/i.test(n) ? 'monospace' : /times|serif|cambria|georgia|garamond|book|mincho|song|minion/i.test(n) && !/sans/i.test(n) ? 'serif' : 'sans-serif');
  return `"${n}"${alt ? `, ${alt}` : ''}, ${generic}`;
}
