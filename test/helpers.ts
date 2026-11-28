import { readFileSync, existsSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

export const FIXTURES = join(dirname(fileURLToPath(import.meta.url)), '..', 'fixtures');
export const hasFixtures = existsSync(join(FIXTURES, 'sample.pdf'));
export function fixture(name: string): Uint8Array { return new Uint8Array(readFileSync(join(FIXTURES, name))); }
export function fixtureFile(name: string, type = ''): File { return new File([fixture(name) as BlobPart], name, { type }); }
