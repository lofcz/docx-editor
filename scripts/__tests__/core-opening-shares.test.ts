// `dist/opening.json` tells a host which files are worth compiling before they run.

import { expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { moduleName, openingShares, recordStillFits } from '../core-opening-shares.mjs';

const core = join(import.meta.dir, '../../packages/core');
const record = JSON.parse(readFileSync(join(core, 'opening-record.json'), 'utf8')) as {
  documents: number;
  modules: Record<string, number>;
};

test('a module has one name in the bundle of the recorder and in the metafile', () => {
  expect(moduleName('src/layout/page.ts')).toBe('src/layout/page.ts');
  expect(moduleName('packages/core/src/layout/page.ts')).toBe('src/layout/page.ts');
  expect(moduleName('../i18n/src/index.ts')).toBe('packages/i18n/src/index.ts');
  expect(moduleName('home/me/docx-editor/packages/i18n/src/index.ts')).toBe(
    'packages/i18n/src/index.ts'
  );
  expect(
    moduleName('../../node_modules/.bun/fflate@0.8.4/node_modules/fflate/esm/browser.js')
  ).toBe('fflate/esm/browser.js');
});

test('the share of a file is that of its modules, by their size in it', () => {
  const shares = openingShares(
    {
      'dist/chunk-A.js': {
        bytes: 1000,
        inputs: {
          'src/a.ts': { bytesInOutput: 600 },
          'src/b.ts': { bytesInOutput: 200 },
          'src/never.ts': { bytesInOutput: 200 },
        },
      },
      'dist/collaboration/replication.js': { bytes: 0, inputs: {} },
      'dist/harfbuzz.wasm': { bytes: 10, inputs: {} },
    },
    { modules: { 'src/a.ts': 0.5, 'src/b.ts': 1 } }
  );
  expect(shares).toEqual({
    version: 1,
    files: { 'chunk-A.js': 0.5, 'collaboration/replication.js': 0 },
  });
});

test('the record still fits the sources', () => {
  expect(record.documents).toBeGreaterThanOrEqual(3);
  // An opening goes through the package, its layout and its painting.
  for (const module of [
    'src/store/package/ooxml-package.ts',
    'src/layout/flow/document-flow.ts',
    'src/output/semantic-paint.ts',
  ])
    expect(record.modules[module]).toBeGreaterThan(0.1);
  // Run `bun scripts/record-core-opening.mjs` when this fails: modules moved or went.
  expect(recordStillFits(record, (name) => existsSync(join(core, name)))).toBeGreaterThan(0.9);
});
