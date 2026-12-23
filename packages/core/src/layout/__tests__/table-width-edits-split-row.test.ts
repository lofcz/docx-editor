import { expect, test } from 'bun:test';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import {
  readOoxmlPart,
  serializeOoxmlPart,
  type OoxmlElement,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { createLayoutSession } from '../layout-session.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { readTableStructure } from '../semantic-table.ts';
import type {
  SemanticLayout,
  TableFragmentRecord,
  TableRowFragmentRecord,
} from '../semantic-records.ts';
import { lay, load, styleCascade } from './table-row-keep-fixtures.ts';

// Page body: 310pt wide, 170pt tall. Exact 14pt lines; columns start at 100pt, no cell margins.
const p = (text: string, pPr = '') =>
  `<w:p><w:pPr>${pPr}<w:widowControl w:val="0"/>` +
  '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;
const tr = (cells: readonly string[], trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const body = (index: number) => tr([0, 1, 2].map((c) => tc(p(`r${index}c${c}`))));
/** Twenty lines in its first cell: taller than a page, so it splits over three pages. */
const tall = (line: (index: number) => string = (i) => `n${i}`, firstPPr = '', trPr = '') =>
  tr(
    [
      tc(Array.from({ length: 20 }, (_, i) => p(line(i), i === 0 ? firstPPr : '')).join('')),
      tc(p('x')),
      tc(p('y')),
    ],
    trPr
  );
const HEADER = tr([tc(p('Head A')), tc(p('Head B')), tc(p('Head C'))], '<w:tblHeader/>');
const MERGED_HEADERS = [
  tr(
    [tc(p('Group') + p('Two'), '<w:vMerge w:val="restart"/>'), tc(p('Top B')), tc(p('C'))],
    '<w:tblHeader/>'
  ),
  tr([tc(p(''), '<w:vMerge/>'), tc(p('Low B')), tc(p('Low C'))], '<w:tblHeader/>'),
];
const BORDERS =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
    .join('') +
  '</w:tblBorders>';
const ZERO_MARGINS =
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
/**
 * Headers, `before` body rows (six by default), the split row (row `headers.length + before`),
 * then `after` body rows (ten by default). `fixed` keeps the grid's 100pt columns.
 */
const table = (
  headers: readonly string[],
  split = tall(),
  shape: { readonly before?: number; readonly after?: number; readonly fixed?: boolean } = {}
) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${BORDERS}${ZERO_MARGINS}` +
  `${shape.fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr>` +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>` +
  [
    ...headers,
    ...Array.from({ length: shape.before ?? 6 }, (_, i) => body(i)),
    split,
    ...Array.from({ length: shape.after ?? 10 }, (_, i) => body(10 + i)),
  ].join('') +
  '</w:tbl>';

const tableNode = (part: OoxmlPart): OoxmlElement =>
  part.root.children
    .find((node) => node.kind === 'body')!
    .children.find((node) => node.kind === 'table')! as OoxmlElement;
const reparsed = (part: OoxmlPart): OoxmlPart => {
  const result = readOoxmlPart(serializeOoxmlPart(part), {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw Error(result.reason);
  return result.part;
};
const paragraphAt = (part: OoxmlPart, row: number, cell: number): string =>
  readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[row]!.cells[cell]!.blocks[0]!.id;
const rowsOf = (layout: SemanticLayout): TableRowFragmentRecord[] =>
  layout.pages
    .flatMap((page) => page.fragments)
    .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table')
    .flatMap((fragment) => fragment.rows);
const occurrences = (layout: SemanticLayout, id: string) =>
  rowsOf(layout).filter((row) => row.id === id);
const lineIds = (row: TableRowFragmentRecord): string[] =>
  row.cells.flatMap((cell) =>
    cell.blocks.flatMap((block) => (block.kind === 'paragraph' ? block.lines : [])).map((l) => l.id)
  );
const lineCount = (rows: readonly TableRowFragmentRecord[]): number =>
  rows.reduce((sum, row) => sum + lineIds(row).length, 0);

/** One edit through a retained session, against the layout of the document opened again. */
function widthEdit(xml: string, row: number, cell: number, text: string, splitRow: number) {
  const part = load(xml);
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache();
  const previous = lay(part, 15, { session, cache });
  const splitId = readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[splitRow]!.id;
  const edit = applyTreeOp(part, {
    op: 'insertText',
    paragraphId: paragraphAt(part, row, cell),
    offset: 0,
    text,
  });
  if (!edit.ok) throw Error(edit.reason);
  const cold = lay(reparsed(edit.part));
  expect(lay(edit.part, 15, { session, cache }).pages).toEqual(cold.pages);
  return { previous, cold, splitId };
}

/** The split row spans three pages, and the edit changed the widths. */
function expectSplitWidthChange(run: ReturnType<typeof widthEdit>): void {
  const before = occurrences(run.previous, run.splitId);
  expect(before.length).toBeGreaterThanOrEqual(3);
  expect(before[0]!.hasContinuation).toBe(true);
  expect(before.at(-1)!.isContinuation).toBe(true);
  const edges = (layout: SemanticLayout) =>
    JSON.stringify(
      layout.pages
        .flatMap((page) => page.fragments)
        .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table')
        .map((fragment) => fragment.columnEdges)
    );
  expect(edges(run.cold)).not.toBe(edges(run.previous));
}

/** Every part of the split row has names of its own for its lines, and no stamp of a page. */
function expectOwnLineIds(run: ReturnType<typeof widthEdit>): void {
  expectSplitWidthChange(run);
  const split = occurrences(run.cold, run.splitId).flatMap(lineIds);
  expect(new Set(split).size).toBe(split.length);
  for (const id of split) expect(id.includes(':occ:')).toBe(false);
}

test('a width edit after a row splits over three pages is a fresh layout', () => {
  const run = widthEdit(table([HEADER]), 3, 1, 'wider ', 7);
  expectOwnLineIds(run);
  // Each continuation opens below its page's repeated header, which has its own stamp.
  const repeats = rowsOf(run.cold).filter((row) => row.isHeaderRepeat);
  expect(repeats.length).toBeGreaterThanOrEqual(2);
  const stamps = repeats.map((row) => lineIds(row)[0]!.split(':occ:')[1]);
  expect(new Set(stamps).size).toBe(repeats.length);
});

test('a width edit inside the split row itself is a fresh layout', () => {
  expectOwnLineIds(widthEdit(table([HEADER]), 7, 2, 'wider ', 7));
});

test('a split row below repeated merged headers is a fresh layout', () => {
  expectOwnLineIds(widthEdit(table(MERGED_HEADERS), 4, 1, 'wider ', 8));
});

test('a split row in a table without header rows is a fresh layout', () => {
  expectOwnLineIds(widthEdit(table([]), 2, 1, 'wider ', 6));
});

test('a width change that rewraps the split row is a fresh layout', () => {
  const run = widthEdit(
    table(
      [HEADER],
      tall(() => 'aaaa bbbb cccc')
    ),
    3,
    1,
    // Wider than the columns can share: the split row's first column narrows and wraps.
    `${'W'.repeat(40)} `,
    7
  );
  expectSplitWidthChange(run);
  expect(lineCount(occurrences(run.cold, run.splitId))).not.toBe(
    lineCount(occurrences(run.previous, run.splitId))
  );
});

test('a split row that keeps together or with the next one is a fresh layout', () => {
  for (const split of [tall(undefined, '', '<w:cantSplit/>'), tall(undefined, '<w:keepNext/>')]) {
    const run = widthEdit(table([HEADER], split), 3, 1, 'wider ', 7);
    expect(occurrences(run.previous, run.splitId).length).toBeGreaterThanOrEqual(2);
  }
});

// Each fixture states what it assumes about the layout; a failed assumption fails first.

/** A paragraph with widow control on and two lines split by a manual break. */
const twoLines = (first: string, second: string) =>
  '<w:p><w:pPr><w:widowControl/>' +
  '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t>${first}</w:t><w:br/><w:t>${second}</w:t></w:r></w:p>`;
/** Twenty two-line paragraphs: widow control keeps each paragraph's lines on one page. */
const tallWidow = tr([
  tc(Array.from({ length: 20 }, (_, i) => twoLines(`n${i}`, `m${i}`)).join('')),
  tc(p('x')),
  tc(p('y')),
]);

test('widow control: a split row of two-line paragraphs is a fresh layout', () => {
  const run = widthEdit(table([HEADER], tallWidow), 3, 1, 'wider ', 7);
  expectSplitWidthChange(run);
  // Assumption: widow control keeps both lines of every paragraph in one occurrence.
  for (const row of occurrences(run.previous, run.splitId))
    for (const block of row.cells[0]!.blocks)
      if (block.kind === 'paragraph') expect(block.lines).toHaveLength(2);
});

test('a split row that ends the table is a fresh layout', () => {
  const run = widthEdit(table([HEADER], tall(), { after: 0 }), 3, 1, 'wider ', 7);
  expectSplitWidthChange(run);
  const last = occurrences(run.previous, run.splitId).at(-1)!;
  // Assumption: the split row's last occurrence is the table's last row.
  expect(rowsOf(run.previous).at(-1)).toBe(last);
});

test('a split row that starts a page is a fresh layout', () => {
  const run = widthEdit(
    table([HEADER], tall(undefined, '<w:pageBreakBefore/>')),
    3,
    1,
    'wider ',
    7
  );
  expect(occurrences(run.previous, run.splitId).length).toBeGreaterThanOrEqual(2);
});

/** The fragment and row index of `row`'s first occurrence. */
function firstOccurrence(layout: SemanticLayout, id: string) {
  for (const page of layout.pages)
    for (const fragment of page.fragments) {
      if (fragment.kind !== 'table') continue;
      const index = fragment.rows.findIndex((row) => row.id === id);
      if (index >= 0) return { fragment, index };
    }
  throw new Error(`no occurrence of ${id}`);
}

test('a split row first placed below repeated headers is a fresh layout', () => {
  // Search for the body-row count that fills a page exactly, so the next page opens with the
  // repeated header and then the split row; no row height is assumed.
  let found: number | undefined;
  for (let before = 6; before <= 16 && found === undefined; before += 1) {
    const xml = table([HEADER], tall(), { before });
    const part = load(xml);
    const id = readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[1 + before]!.id;
    const { fragment, index } = firstOccurrence(lay(part), id);
    if (index > 0 && fragment.rows.slice(0, index).every((row) => row.isHeaderRepeat))
      found = before;
  }
  expect(found).toBeDefined();
  const run = widthEdit(table([HEADER], tall(), { before: found! }), 3, 1, 'wider ', 1 + found!);
  expect(occurrences(run.previous, run.splitId).length).toBeGreaterThanOrEqual(2);
});
