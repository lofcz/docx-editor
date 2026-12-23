// Writes packages/core/dist/opening.json. See `core-opening-shares.mjs`.

import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { openingShares } from './core-opening-shares.mjs';

const core = join(dirname(fileURLToPath(import.meta.url)), '../packages/core');
const read = (path) => JSON.parse(readFileSync(join(core, path), 'utf8'));

const { outputs } = read('dist/metafile-esm.json');
const shares = openingShares(outputs, read('opening-record.json'));
const largest = Math.max(...Object.values(shares.files));
// Nothing runs: the names of the record and of the metafile do not meet any more.
if (!(largest > 0.1)) throw new Error('No file of dist runs in the recorded opening.');
writeFileSync(join(core, 'dist/opening.json'), `${JSON.stringify(shares, null, 2)}\n`);
