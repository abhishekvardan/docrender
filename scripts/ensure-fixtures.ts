// Regenerates the fixture corpus when any file is missing (large fixtures are not committed).
import { existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
const need = ['sample.pdf', 'sample.xlsx', 'large.log', 'large.json', 'large-300-pages.pdf'];
if (need.some((f) => !existsSync(`fixtures/${f}`))) execFileSync(process.execPath, ['--import', 'tsx', 'scripts/make-fixtures.ts'], { stdio: 'inherit' });
