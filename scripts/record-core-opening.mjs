// Records which code of @docx-editor.dev/core runs when a document opens, for `opening-record.json`.
//
//   bun scripts/record-core-opening.mjs <docx> [<docx> ...]
//
// It opens each document in Chromium with V8's call counts on, from the load of the page until
// the last page is laid out, and writes the mean share of each module. Only names of modules and
// shares are written, nothing of the documents. Take documents that readers open often: a short
// one, a long one, and one from an earlier converter. Run it again when the way a document opens
// has changed; `scripts/__tests__/core-opening-shares.test.ts` fails when the record is too old.

import { createServer } from 'node:http';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from '@playwright/test';
import { moduleName } from './core-opening-shares.mjs';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const documents = process.argv.slice(2);
if (documents.length === 0) throw new Error('Name at least one .docx file.');

const work = mkdtempSync(join(tmpdir(), 'core-opening-'));
const source = (path) => JSON.stringify(join(root, 'packages', path));
writeFileSync(
  join(work, 'page.ts'),
  `import { progressiveOpenPending } from ${source('core/src/editor/surface-progressive-open.ts')};
import { createDocxEditor } from ${source('core/src/editor/docx-editor.ts')};
import { packagedFonts } from ${source('fonts/src/index.ts')};
const page = globalThis as any;
page.openDocument = async () => {
  const document = new Uint8Array(await (await fetch('/document')).arrayBuffer());
  const container = window.document.getElementById('mount')!;
  const fonts = packagedFonts({ loading: 'lazy' } as any);
  const editor = createDocxEditor({ container, author: 'Reader', document, fonts } as any) as any;
  let settled = 0;
  while (settled < 10) {
    await new Promise((resolve) => setTimeout(resolve, 100));
    settled = editor.surface && !progressiveOpenPending(editor.surface) ? settled + 1 : 0;
  }
};
`
);

/** The bundle, with a comment in front of each module that names it. */
const built = await Bun.build({
  entrypoints: [join(work, 'page.ts')],
  target: 'browser',
  external: ['module', 'fs', 'node:*'],
  root,
});
if (!built.success) throw new AggregateError(built.logs, 'The page was not built.');
const bundle = await built.outputs[0].text();
const starts = [...bundle.matchAll(/^\/\/ (\S+\.(?:ts|js|mjs|cjs))$/gm)].map((match) => ({
  at: match.index,
  name: moduleName(match[1]),
}));

const styles = readFileSync(join(root, 'packages/core/src/styles/editor.css'), 'utf8');
const html = `<!doctype html><meta charset="utf-8"><style>${styles.replace(/@(import|tailwind)[^;]*;/g, '')}
#scroller { height: 700px; width: 1100px; overflow: auto; position: relative }</style>
<div class="docx-editor"><div id="scroller" class="docx-editor__scroll-container"><div id="mount"></div></div></div>
<script type="module" src="/page.js"></script>`;
let current = '';
const assets = ['packages/fonts/assets', 'packages/core/dist'].map((path) => join(root, path));
const server = createServer(({ url = '/' }, response) => {
  const path = url.split('?')[0];
  const send = (type, body) => response.setHeader('content-type', type).end(body);
  if (path === '/') return send('text/html', html);
  if (path === '/page.js') return send('text/javascript', bundle);
  if (path === '/document') return send('application/octet-stream', readFileSync(current));
  const file = assets.map((folder) => join(folder, basename(path))).find(existsSync);
  if (!file) return response.writeHead(404).end();
  return send(file.endsWith('.wasm') ? 'application/wasm' : 'font/ttf', readFileSync(file));
});
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));

/** Which characters of the bundle are in a function that ran, without those inside that did not. */
function ranIn(functions) {
  const ran = new Uint8Array(bundle.length);
  const ranges = functions.map(({ ranges: [range] }) => range);
  ranges.sort((a, b) => a.startOffset - b.startOffset || b.endOffset - a.endOffset);
  for (const { startOffset, endOffset, count } of ranges)
    ran.fill(count > 0 ? 1 : 0, startOffset, endOffset);
  return ran;
}

const browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH });
const sums = new Map();
try {
  for (const document of documents) {
    current = document;
    const page = await browser.newPage({ viewport: { width: 1200, height: 720 } });
    const session = await page.context().newCDPSession(page);
    await session.send('Profiler.enable');
    await session.send('Profiler.startPreciseCoverage', { callCount: true, detailed: false });
    await page.goto(`http://127.0.0.1:${server.address().port}/`);
    await page.waitForFunction(() => globalThis.openDocument);
    await page.evaluate(() => globalThis.openDocument());
    const { result } = await session.send('Profiler.takePreciseCoverage');
    const script = result.find(({ url }) => url.endsWith('/page.js'));
    // The outermost range is the script itself, which always runs.
    const functions = script.functions.filter(
      ({ ranges: [range] }) => range.startOffset > 0 || range.endOffset < bundle.length - 1
    );
    const ran = ranIn(functions);
    starts.forEach(({ at, name }, index) => {
      const end = starts[index + 1]?.at ?? bundle.length;
      let count = 0;
      for (let position = at; position < end; position += 1) count += ran[position];
      sums.set(name, (sums.get(name) ?? 0) + count / (end - at) / documents.length);
    });
    await page.close();
  }
} finally {
  await browser.close();
  server.close();
  rmSync(work, { recursive: true, force: true });
}

const modules = {};
for (const [name, share] of [...sums].sort(([a], [b]) => (a < b ? -1 : 1)))
  if (share >= 0.01 && !name.endsWith('page.ts')) modules[name] = Math.round(share * 100) / 100;
writeFileSync(
  join(root, 'packages/core/opening-record.json'),
  `${JSON.stringify({ documents: documents.length, modules }, null, 2)}\n`
);
console.log(`${Object.keys(modules).length} modules from ${documents.length} documents.`);
