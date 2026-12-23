// Whole documents with positioned tables through the layout entry, page by page as stored, and
// after any order of edits.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { applyTreeOp } from '../../../../../store/store/tree-ops.ts';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { layoutContext } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../../../index.ts';
import { layoutSemanticDocumentSteps } from '../../../../semantic-layout.ts';
import type {
  BlockFragmentRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
  TableFragmentRecord,
} from '../../../../semantic-records.ts';
import { shown } from '../../../__tests__/document-stories.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';
import { outlineWithFloats } from './float-outline.ts';
import { document } from './frame-stories.ts';
import { documentWithNotes, randomBody, type Wanted } from './positioned-stories.ts';

setDefaultTimeout(240_000);

const KINDS: Readonly<Record<string, Wanted>> = {
  text: { from: 'text' },
  page: { from: 'page' },
  tall: { from: 'both', tall: true },
  raised: { from: 'text', raised: true },
  pairs: { from: 'both', pairs: true },
  tables: { from: 'both', tables: true },
  pictures: { from: 'both', pictures: true },
  notes: { from: 'both', notes: true },
};

/** Stories whose pages are not those of the engine before. */
const DIFFERENT: Readonly<Record<string, readonly string[]>> = {
  text: ['3/15', '3/12', '11/12'],
  page: ['3/15', '6/15', '6/12'],
  tall: ['7/15'],
  raised: ['6/15', '6/12'],
  pairs: ['1/15', '1/12', '6/15', '6/12', '7/15', '7/12', '10/15', '10/12', '11/15'],
  tables: ['5/15', '7/15', '7/12', '11/12'],
  pictures: ['1/15', '1/12', '3/15', '7/15', '7/12'],
  notes: ['1/15', '3/15', '3/12', '9/15'],
};

/** What was wrong there, or decided another way. */
const REASONS: Readonly<Record<string, string>> = {
  text: 'the table stood alone on a page that its anchor had left, or a line below it kept its wrap',
  page: 'text ran over the table, or a page stayed empty',
  tall: 'a table that moved on lost its offset and the text beside it',
  raised: 'the table hung over the end of the sheet',
  pairs: 'a table that moved on took the whole width, or covered one that refuses overlap',
  tables: 'text ran over the table, or the table stood apart from its anchor',
  pictures: 'a picture in a cell pushed text outside the table',
  notes: 'the table was cut although it and its notes fit the page',
};

/** Stories where the first word beside the table was cut, with room for it on the other side. */
const CUT: readonly string[] = [
  ...['tall 7/12', 'tall 10/15', 'tall 10/12', 'pairs 11/12', 'tables 11/15', 'notes 11/15'],
];
const CUT_REASON = 'a word was cut beside the table, with room for it on the other side';

/** Stories where text went below a table, because a picture further down kept it in the text run. */
const BELOW: readonly string[] = ['pictures 11/15', 'pictures 11/12'];
const BELOW_REASON = 'text stood below a table whose cells no picture reaches, not beside it';

/** Stories where a table goes to the next page as a whole (`leavesFirstRowAlone`). */
const ALONE: readonly string[] = [
  ...['text 11/15', 'tables 10/15', 'tables 10/12', 'pictures 6/15', 'pictures 6/12'],
  ...['pictures 10/15', 'pictures 10/12'],
];
const ALONE_REASON = 'the first row of a table stood alone at the foot of a page';

const storyOf = (seed: number, wanted: Wanted, mode: number) => {
  const body = randomBody(seed, wanted);
  return wanted.notes ? documentWithNotes(body, seed, mode) : document(body, mode);
};

const isTable = (block: BlockFragmentRecord): block is TableFragmentRecord =>
  block.kind === 'table';
const isText = (block: BlockFragmentRecord): block is ParagraphFragmentRecord =>
  block.kind === 'paragraph';

/** Words that stand over a table of their page. */
function covered({ pages }: SemanticLayout): number {
  let words = 0;
  for (const { fragments } of pages)
    for (const { box: table } of fragments.filter(isTable))
      for (const { box, text } of fragments.filter(isText).flatMap(({ lines }) =>
        lines.flatMap((line) =>
          line.spans.map(({ text, box: { x, width } }) => ({
            text,
            box: { ...line.box, x, width },
          }))
        )
      ))
        if (
          text.trim() &&
          box.x < table.x + table.width - 6 &&
          box.x + box.width > table.x + 6 &&
          box.y < table.y + table.height - 1 &&
          box.y + box.height > table.y + 1
        )
          words += 1;
  return words;
}

const stored = storedPages(import.meta.dir, 'positioned-tables');

for (const [name, wanted] of Object.entries(KINDS))
  test(`positioned tables, ${name}`, () => {
    let [tables, over] = [0, 0];
    for (let seed = 1; seed <= 12; seed += 1)
      for (const mode of [15, 12]) {
        const { part, options } = storyOf(seed, wanted, mode);
        const layout = layoutSemanticDocument(part, 1, options);
        tables += layout.pages
          .flatMap(({ fragments }) => fragments)
          .filter((block) => isTable(block) && block.positioned).length;
        over += covered(layout);
        const id = `${seed}/${mode}`;
        const reason = DIFFERENT[name]!.includes(id)
          ? REASONS[name]!
          : CUT.includes(`${name} ${id}`)
            ? CUT_REASON
            : BELOW.includes(`${name} ${id}`)
              ? BELOW_REASON
              : ALONE.includes(`${name} ${id}`)
                ? ALONE_REASON
                : undefined;
        const notes = layout.pages.map(({ footnotes }) =>
          (footnotes?.notes ?? []).map(({ scopeId, box }) => [scopeId, box.y, box.height])
        );
        const outline = outlineWithFloats(layout);
        stored.expect(`${name} ${id}`, wanted.notes ? { outline, notes } : outline, reason);
      }
    expect(tables).toBeGreaterThan(20);
    expect(over).toBe(0);
  });

function edit(part: OoxmlPart, random: ReturnType<typeof randomFrom>): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
  const at = random(paragraphs.length);
  const { id } = paragraphs[at]!;
  const text = random(2) ? 'x' : 'many words '.repeat(9);
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    { op: 'insertText', paragraphId: id, offset: 0, text },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

/**
 * The pages, with the floats of each numbered from 0. A float names its place in the story only to
 * be put in order with the others of its page, and a page that is kept keeps the numbers it had.
 */
const pagesOf = (layout: SemanticLayout): unknown =>
  shown(layout).map((page) => {
    const orders = new Set<number>();
    JSON.stringify(page, (key, value: unknown) => {
      if (key === 'sourceOrder') orders.add(value as number);
      return value;
    });
    const ranks = [...orders].sort((left, right) => left - right);
    return JSON.parse(
      JSON.stringify(page, (key, value: unknown) =>
        key === 'sourceOrder' ? ranks.indexOf(value as number) : value
      )
    ) as unknown;
  });

test('any order of edits, undo and dropped passes gives fresh pages', () => {
  const did = { edit: 0, undo: 0, dropped: 0 };
  let [filled, all] = [0, 0];
  for (let seed = 1; seed <= 12; seed += 1) {
    const wanted: Wanted = { from: 'both', tall: seed % 3 === 0, pairs: true, pictures: true };
    const { part, options } = document(randomBody(seed, wanted), seed % 2 ? 15 : 12);
    const optionsOf = (version: OoxmlPart) => ({
      ...options,
      inlineDrawingLayout: layoutContext(version),
    });
    const random = randomFrom(seed + 700);
    const session = createLayoutSession();
    const history = [part];
    let [at, revision] = [0, 1];
    layoutSemanticDocument(part, revision, { ...options, session });
    for (let step = 0; step < 12; step += 1) {
      if (random(3) === 0 && history.length > 1) {
        at = random(history.length);
        did.undo += 1;
      } else {
        const next = edit(history[at]!, random);
        if (next === history[at]) continue;
        history.splice(at + 1, history.length, next);
        at += 1;
        did.edit += 1;
      }
      revision += 1;
      const version = history[at]!;
      const own = { ...optionsOf(version), session };
      if (random(3) === 0) {
        const steps = layoutSemanticDocumentSteps(version, revision, own);
        let left = 1 + random(4);
        while (left > 0 && !steps.next().done) left -= 1;
        if (left === 0) {
          did.dropped += 1;
          continue;
        }
      }
      const layout = layoutSemanticDocument(version, revision, own);
      filled += session.story!.flow.filled;
      all += layout.pages.length;
      expect({ seed, step, pages: pagesOf(layout) }).toEqual({
        seed,
        step,
        pages: pagesOf(layoutSemanticDocument(version, revision, optionsOf(version))),
      });
    }
  }
  console.log('positioned tables', did, { filled, all });
  expect(Math.min(did.edit, did.undo, did.dropped)).toBeGreaterThan(10);
});
