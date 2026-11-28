// Converts every fixture with toLLM in Node and writes bench/out/llm/<file>.md + a size table.
//   npx tsx bench/smoke-llm.ts
import { readFileSync, readdirSync, writeFileSync, mkdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { toLLM } from '../src/llm/index';

const here = path.dirname(fileURLToPath(import.meta.url));
const FX = path.join(here, '..', 'fixtures');
const OUT = path.join(here, 'out', 'llm');
mkdirSync(OUT, { recursive: true });
const files = [...readdirSync(FX).map((f) => f), ...readdirSync(path.join(FX, 'py')).map((f) => `py/${f}`)]
  .filter((f) => !f.startsWith('_') && statSync(path.join(FX, f)).isFile() && !f.endsWith('.json.gz'));
const rows: string[] = ['| File | Format | Bytes | Tokens (est.) | ms |', '|---|---|---|---|---|'];
for (const f of files) {
  const bytes = readFileSync(path.join(FX, f));
  const t0 = performance.now();
  try {
    const d = await toLLM({ data: new Uint8Array(bytes), name: path.basename(f) });
    writeFileSync(path.join(OUT, `${path.basename(f)}.md`), d.text);
    rows.push(`| ${f} | ${d.format} | ${bytes.length.toLocaleString('en-US')} | ${d.tokensEstimate.toLocaleString('en-US')} | ${Math.round(performance.now() - t0)} |`);
  } catch (e) {
    rows.push(`| ${f} | – | ${bytes.length.toLocaleString('en-US')} | ${(e as Error).message.slice(0, 80)} | |`);
  }
}
console.log(rows.join('\n'));
