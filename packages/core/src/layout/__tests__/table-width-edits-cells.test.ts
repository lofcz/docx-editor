import { expect, test } from 'bun:test';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import {
  readOoxmlPart,
  serializeOoxmlPart,
  type OoxmlElement,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { createLayoutSession } from '../layout-session.ts';
import { caretAt } from '../semantic-interaction.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { readTableStructure } from '../semantic-table.ts';
import type { SemanticLayout, TableFragmentRecord } from '../semantic-records.ts';
import { lay, load, styleCascade } from './table-row-keep-fixtures.ts';

// Page body: 310pt wide, 170pt tall, twelve 14pt lines. Token text is 6pt per character.
/** `pPr` holds properties that precede `w:spacing` in `CT_PPr`, `trailing` those after it. */
const p = (text: string, pPr = '', trailing = '') =>
  `<w:p><w:pPr><w:widowControl w:val="0"/>${pPr}` +
  `<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>${trailing}</w:pPr>` +
  (text ? `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>` : '') +
  '</w:p>';
const tc = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;
const tr = (cells: readonly string[], trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const BORDERS =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
    .join('') +
  '</w:tblBorders>';
const MARGINS =
  '<w:tblCellMar><w:top w:w="20" w:type="dxa"/><w:left w:w="60" w:type="dxa"/>' +
  '<w:bottom w:w="20" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tblCellMar>';
const autofit = (rows: readonly string[], columns = 3) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${BORDERS}${MARGINS}</w:tblPr>` +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.join('')}</w:tbl>`;

// Alignments, indents and vertical centring that a moved line must reproduce exactly.
const FORMATS = [
  '',
  '<w:jc w:val="center"/>',
  '<w:jc w:val="right"/>',
  '<w:jc w:val="both"/>',
  '<w:ind w:left="120" w:right="80" w:firstLine="100"/>',
  '<w:ind w:left="200" w:hanging="100"/><w:jc w:val="center"/>',
];
const tokenRow = (i: number) =>
  tr(
    [0, 1, 2].map((c) =>
      tc(
        // Some empty cells: an empty line places its content edge from the line indent.
        p((i * 3 + c) % 7 === 0 ? '' : `R${i}C${c}`, '', FORMATS[(i + c) % FORMATS.length]),
        c === 1 ? '<w:vAlign w:val="center"/>' : c === 2 ? '<w:vAlign w:val="bottom"/>' : ''
      )
    ),
    i % 4 === 0 ? '<w:trHeight w:val="400" w:hRule="atLeast"/>' : ''
  );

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
const edges = (layout: SemanticLayout): string =>
  JSON.stringify(
    layout.pages
      .flatMap((page) => page.fragments)
      .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table')
      .map((fragment) => [fragment.box.x, fragment.columnEdges])
  );
const paragraphAt = (part: OoxmlPart, row: number, cell: number): string =>
  readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[row]!.cells[cell]!.blocks[0]!.id;
/** Type `text` into a cell through a retained session, checking every step against cold. */
function burst(
  start: OoxmlPart,
  paragraphId: string,
  text: string,
  retained?: {
    session: ReturnType<typeof createLayoutSession>;
    cache: ReturnType<typeof createParagraphLayoutCache>;
  }
) {
  const session = retained?.session ?? createLayoutSession();
  const cache = retained?.cache ?? createParagraphLayoutCache();
  let part = start;
  let previous = lay(part, 15, { session, cache });
  let widthChanges = 0;
  for (const [index, character] of [...text].entries()) {
    const edit = applyTreeOp(part, {
      op: 'insertText',
      paragraphId,
      offset: index,
      text: character,
    });
    if (!edit.ok) throw Error(edit.reason);
    part = edit.part;
    const updated = lay(part, 15, { session, cache });
    expect(updated.pages).toEqual(lay(reparsed(part)).pages);
    if (edges(previous) !== edges(updated)) widthChanges += 1;
    previous = updated;
  }
  return { widthChanges, part, session, cache };
}

test('rows of one line', () => {
  const part = load(autofit(Array.from({ length: 30 }, (_, i) => tokenRow(i))));
  const result = burst(part, paragraphAt(part, 13, 1), 'WIDER');
  expect(result.widthChanges).toBeGreaterThan(2);
});

test('empty cells and repeated header rows', () => {
  const header = tr([tc(p('Head0')), tc(p('Head1')), tc(p('Head2'))], '<w:tblHeader/>');
  const rows = Array.from({ length: 40 }, (_, i) =>
    tr([0, 1, 2].map((c) => tc(p((i + c) % 3 === 0 ? '' : `R${i}C${c}`))))
  );
  const part = load(autofit([header, ...rows]));
  const result = burst(part, paragraphAt(part, 21, 1), 'WIDTHWIDTHWIDTH');
  expect(result.widthChanges).toBeGreaterThan(1);
});

test('a merged header repeats over the body groups of every width, through undo', () => {
  const headers = [
    tr([tc(p('Head'), '<w:vMerge w:val="restart"/>'), tc(p('A')), tc(p('B'))], '<w:tblHeader/>'),
    tr([tc(p(''), '<w:vMerge/>'), tc(p('C')), tc(p('D'))], '<w:tblHeader/>'),
  ];
  const rows = Array.from({ length: 60 }, (_, index) =>
    tr([0, 1, 2].map((cell) => tc(p(`R${index}C${cell}`))))
  );
  const part = load(autofit([...headers, ...rows]));
  const result = burst(part, paragraphAt(part, 31, 1), 'WIDTHWIDTHWIDTH');
  expect(result.widthChanges).toBeGreaterThan(3);
  const undone = lay(part, 15, { session: result.session, cache: result.cache });
  expect(undone.pages).toEqual(lay(reparsed(part)).pages);
});

// A repeated row of continuations holds no line, so its repeat carries no page occurrence of
// its own. It takes the occurrence of the other rows of its repeat.
test('a repeated header with a row of continuations', () => {
  const restart = '<w:vMerge w:val="restart"/>';
  const headers = [
    tr([tc(p('Head'), restart), tc(p('A'), restart), tc(p('B'), restart)], '<w:tblHeader/>'),
    tr(
      [0, 1, 2].map(() => tc(p(''), '<w:vMerge/>')),
      '<w:tblHeader/>'
    ),
  ];
  const rows = Array.from({ length: 60 }, (_, index) =>
    tr([0, 1, 2].map((cell) => tc(p(`R${index}C${cell}`))))
  );
  const part = load(autofit([...headers, ...rows]));
  const result = burst(part, paragraphAt(part, 31, 1), 'WIDTHWIDTHWIDTH');
  expect(result.widthChanges).toBeGreaterThan(3);
});

// A lone merge restart floors its row above a shorter line (`unsizedRowFloorPt`).
test('rows of lone merge restarts keep their floor when an edit moves them', () => {
  const restart = '<w:vMerge w:val="restart"/>';
  const hidden = '<w:vMerge w:val="restart"/><w:hideMark/>';
  const merged = [
    tr([tc(p('Head'), restart), tc(p('A')), tc(p('B'))]),
    tr([tc(p(''), '<w:vMerge/>'), tc(p('C')), tc(p('D'))]),
  ];
  const rows = Array.from({ length: 24 }, (_, index) =>
    tr([0, 1, 2].map((cell) => tc(p(`L${index}C${cell}`), hidden)))
  );
  const part = load(autofit([...merged, ...rows]));
  // Every step equals a cold layout; typing wraps the edited cell and moves the rows below.
  burst(part, paragraphAt(part, 4, 0), ' wider and wider text that wraps');
});

test('undo goes back to the original widths', () => {
  const part = load(autofit(Array.from({ length: 30 }, (_, i) => tokenRow(i))));
  const result = burst(part, paragraphAt(part, 13, 1), 'WIDE');
  const undone = lay(part, 15, {
    session: result.session,
    cache: result.cache,
  });
  expect(undone.pages).toEqual(lay(part).pages);
});

for (const [name, content] of [
  ['a trailing space', (i: number) => p(`A${i} `)],
  ['two paragraphs', (i: number) => p(`P${i}`) + p('Q')],
  ['paragraph shading', (i: number) => p(`S${i}`, '<w:shd w:val="clear" w:fill="FFEE00"/>')],
] as const)
  test(`cells with ${name} `, () => {
    const rows = Array.from({ length: 30 }, (_, i) =>
      tr([tc(content(i)), tc(p(`R${i}C1`)), tc(p(`R${i}C2`))])
    );
    const part = load(autofit(rows));
    const result = burst(part, paragraphAt(part, 13, 1), 'WIDER');
    expect(result.widthChanges).toBeGreaterThan(0);
  });

test('cells with ordinary inner spaces', () => {
  const rows = Array.from({ length: 30 }, (_, i) =>
    tr([tc(p(`Item ${i} (net) 1.5`)), tc(p(`R${i} C1`)), tc(p(` R${i}  C2`))])
  );
  const part = load(autofit(rows));
  const result = burst(part, paragraphAt(part, 13, 1), 'WIDER');
  expect(result.widthChanges).toBeGreaterThan(0);
});

test('a line that wraps at the new width', () => {
  // The long token in row 5 fits only while its column keeps its share of the table.
  const rows = Array.from({ length: 30 }, (_, i) =>
    tr([tc(p(i === 5 ? 'L'.repeat(16) : `R${i}C0`)), tc(p(`R${i}C1`)), tc(p(`R${i}C2`))])
  );
  const part = load(autofit(rows));
  const result = burst(part, paragraphAt(part, 13, 1), 'MUCHWIDERTEXTHERE');
  expect(result.widthChanges).toBeGreaterThan(0);
});

test('saved page breaks, and the caret in the rows', () => {
  const rows = Array.from({ length: 30 }, (_, i) =>
    tokenRow(i).replaceAll('<w:t ', '<w:lastRenderedPageBreak/><w:t ')
  );
  const part = load(autofit(rows));
  const result = burst(part, paragraphAt(part, 13, 1), 'WIDER');
  expect(result.widthChanges).toBeGreaterThan(2);
  const retained = lay(result.part, 15, {
    session: result.session,
    cache: result.cache,
  });
  const cold = lay(reparsed(result.part));
  const paragraphId = paragraphAt(result.part, 7, 2);
  for (const offset of [0, 1, 4]) {
    const position = { paragraphId, offset };
    expect(caretAt(retained, position)).not.toBeNull();
    expect(caretAt(retained, position)).toEqual(caretAt(cold, position));
  }
});

test('long numbers that wrap, through typing and undo', () => {
  const headers = [
    tr([tc(p('Head'), '<w:vMerge w:val="restart"/>'), tc(p('A')), tc(p('B'))], '<w:tblHeader/>'),
    tr([tc(p(''), '<w:vMerge/>'), tc(p('C')), tc(p('D'))], '<w:tblHeader/>'),
  ];
  const rows = Array.from({ length: 60 }, (_, index) =>
    tr(
      [
        tc(p('1234567890123456789012345678901234567890', '', '<w:ind w:left="-15"/>')),
        tc(p('9876543210987654321098765432109876543210')),
        tc(index === 9 ? p('End').replace('w:line="280"', 'w:line="560"') : p('End')),
      ],
      '<w:cantSplit/>'
    )
  );
  const part = load(autofit([...headers, ...rows]));
  const initial = burst(part, paragraphAt(part, 31, 2), 'WIDTHWIDTHWIDTH');
  expect(initial.widthChanges).toBeGreaterThan(3);
  const result = burst(initial.part, paragraphAt(initial.part, 11, 2), 'WWWWWWWWWW', initial);
  const undone = lay(part, 15, {
    session: result.session,
    cache: result.cache,
  });
  expect(undone.pages).toEqual(lay(reparsed(part)).pages);
});

test('rows without continuations charge the merge budget even when the cell walk can be skipped', async () => {
  const { layoutRowFragment } = await import('../semantic-table-layout.ts');
  const { finalizeTableRows } = await import('../table-fragment-finalize.ts');
  const { bodyLineId } = await import('../body-line-id.ts');
  const { measurer } = await import('./table-row-keep-fixtures.ts');
  const part = load(autofit([tokenRow(0), tokenRow(1)]));
  const structure = readTableStructure(tableNode(part), 310, 0, styleCascade)!;
  const rows = structure.rows.map(
    (row, i) =>
      layoutRowFragment(row, structure.columnWidthsPt, 0, i * 32, false, 0, {
        measurer,
        styleCascade,
        producer: 'unit',
        nextLineId: bodyLineId,
        compatibilityMode: 15,
        displayMode: 'all-markup',
      }).record
  );
  for (const limit of [0, 4, 6, 10]) {
    const budget = { cellsRemaining: limit };
    const checked = { cellsRemaining: limit };
    const work = { cellsVisited: 0, columnLookups: 0, restartsFinalized: 0 };
    const actual = finalizeTableRows(rows, structure, structure.rows, undefined, budget);
    const expected = finalizeTableRows(rows, structure, structure.rows, undefined, checked, work);
    expect(budget).toEqual(checked);
    expect(work.cellsVisited).toBe(Math.min(6, limit));
  }
});
