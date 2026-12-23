/* eslint-disable no-console */
// The page that `key-work.ts` runs in Node: it opens a document of the asked length, types in the
// middle of it, and prints how often each function ran and how often each block in it ran.
//
// V8 counts calls and blocks exactly (`Profiler.startPreciseCoverage`), so the numbers do not
// depend on the machine or its load.

import { Session } from 'node:inspector/promises';
import {
  createFootnoteDocx,
  sectPr,
  SENTENCE,
} from '../../packages/core/src/export/__tests__/footnote-export-docx-fixture.ts';
import {
  pendingWork,
  settled,
} from '../../packages/core/src/editor/__tests__/settled-layout-oracle-fixture.ts';
import { createDocxEditor } from '../../packages/core/src/editor/docx-editor.ts';
import {
  collectReviewItems,
  findNode,
  revisionItemsOf,
} from '../../packages/core/src/store/index.ts';

const pages = Number(process.argv[2]);
const KEYS = 10;
/** Paragraphs on one page of the fixture. */
const PER_PAGE = 12;
const PAGES_PER_SECTION = 7;

const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
/** A short table of contents (TOC, ECMA-376 Part 1, 17.16.5.68). */
const CONTENTS =
  `<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>` +
  `${field('separate')}<w:r><w:t>Contents</w:t></w:r></w:p>` +
  `<w:p><w:r><w:t>First part</w:t></w:r>${field('end')}</w:p>`;

/**
 * Text with a table of contents, a footnote on some pages, and sections: the parts of a long
 * document that make each pass and each reader look at more than the paragraph.
 */
function documentOf(pageCount: number): Uint8Array {
  const docx = createFootnoteDocx();
  const body: string[] = [CONTENTS];
  for (let page = 0; page < pageCount; page += 1)
    for (let line = 0; line < PER_PAGE; line += 1)
      body.push(
        docx.paragraph(SENTENCE.repeat(2), {
          pPr:
            (line === 0 && page > 0 ? '<w:pageBreakBefore/>' : '') +
            (line === PER_PAGE - 1 && page % PAGES_PER_SECTION === PAGES_PER_SECTION - 1
              ? sectPr({ type: 'nextPage' })
              : ''),
          after: line === 3 && page % 5 === 1 ? docx.noteReference(1) : '',
        })
      );
  return docx.bytes(body.join(''));
}

const work = pendingWork();
// The whole editor with a review module, as an app opens it: its toolbar state, its review queue,
// and its change marks read the layout too.
const container = document.createElement('div');
document.body.append(container);
const editor = createDocxEditor({
  container,
  author: 'Bench',
  document: documentOf(pages),
  modules: [
    {
      id: 'review',
      review: {
        displayModes: ['all-markup', 'simple-markup', 'proposed', 'original'],
        collectReviewItems,
        revisionItemsOfParagraph(part, id) {
          const root = findNode(part, id);
          return root?.kind === 'paragraph' ? revisionItemsOf({ ...part, root }) : [];
        },
      },
    },
  ],
});
// A long document opens over several turns.
for (let turn = 0; !editor.surface && turn < 1000; turn += 1) await work.turn();
const surface = editor.surface;
if (!surface) throw new Error('The document did not open');
const live = { surface, container };
await settled(live, work);
const ids = surface.session.paragraphIds();
// The same place on a page in every length: a paragraph without a note, away from page edges.
const paragraphId = ids[2 + Math.floor(pages / 2) * PER_PAGE + 6]!;
surface.setSelection({ anchor: { paragraphId, offset: 9 }, head: { paragraphId, offset: 9 } });
const type = async (): Promise<void> => {
  surface.type('x');
  await settled(live, work);
};
// A pass stops for the screen when its time is up. With the clock stopped it never does, so a
// slow machine does the same work in the same steps as a fast one.
performance.now = () => 0;
Date.now = () => 0;
// The first keys fill caches that every later key uses.
for (let key = 0; key < 4; key += 1) await type();

const inspector = new Session();
inspector.connect();
await inspector.post('Profiler.enable');
await inspector.post('Profiler.startPreciseCoverage', { callCount: true, detailed: true });
await inspector.post('Profiler.takePreciseCoverage');
for (let key = 0; key < KEYS; key += 1) await type();
const { result } = await inspector.post('Profiler.takePreciseCoverage');

const functions: Record<string, { calls: number; work: number }> = {};
for (const script of result) {
  if (!script.url.startsWith('file:')) continue;
  for (const { functionName, ranges } of script.functions) {
    const calls = ranges[0]!.count;
    if (calls === 0) continue;
    const name = `${functionName || '(anonymous)'}@${ranges[0]!.startOffset}`;
    // A loop shows as a block that ran more often than its function.
    const most = ranges.reduce((high, range) => Math.max(high, range.count), 0);
    functions[name] = { calls: calls / KEYS, work: most / KEYS };
  }
}
console.log(JSON.stringify({ pages: surface.publishedLayout().pages.length, functions }));
process.exit(0);
