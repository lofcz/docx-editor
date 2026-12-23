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
  BlockFragmentRecord,
  SemanticLayout,
  TableFragmentRecord,
} from '../semantic-records.ts';
import { lay, load, styleCascade } from './table-row-keep-fixtures.ts';

// Page body: 310pt wide, 170pt tall. Exact 14pt lines; a one-line row is 14.5pt tall.
const p = (text: string, pPr = '') =>
  `<w:p><w:pPr>${pPr}<w:widowControl w:val="0"/>` +
  '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (content: string) => `<w:tc><w:tcPr></w:tcPr>${content}</w:tc>`;
const tr = (cells: readonly string[], trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const row = (name: string, trPr = '', pPr = '') =>
  tr([tc(p(`${name}c0`, pPr)), tc(p(`${name}c1`, pPr)), tc(p(`${name}c2`))], trPr);
/** Three lines in its first cell: 42.5pt, taller than the room the page leaves it. */
const tallRow = (trPr = '<w:cantSplit/>') =>
  tr([tc(p('n1') + p('n2') + p('n3')), tc(p('n')), tc(p('n'))], trPr);
const BORDERS =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
    .join('') +
  '</w:tblBorders>';
const ZERO_MARGINS =
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
const autofit = (rows: readonly string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${BORDERS}${ZERO_MARGINS}</w:tblPr>` +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`;
/** Nine one-line rows fill page one to 131pt; the tall row cannot start in the 39pt left. */
const bodyRows = (count = 9, trPr = '', pPr = '') =>
  Array.from({ length: count }, (_, i) => row(`r${i}`, trPr, pPr));
const tail = Array.from({ length: 6 }, (_, i) => row(`t${i}`));
/** Wraps the edited cell once its column stops widening. */
const WRAPPING = ' Supercalifragilistic expialidocious more words here';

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
const paragraphAt = (part: OoxmlPart, rowIndex: number, cell: number): string =>
  readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[rowIndex]!.cells[cell]!.blocks[0]!
    .id;

function lineTotal(blocks: readonly BlockFragmentRecord[]): number {
  let total = 0;
  for (const block of blocks) {
    if (block.kind === 'paragraph') total += block.lines.length;
    else
      for (const placed of block.rows)
        for (const cell of placed.cells) total += lineTotal(cell.blocks);
  }
  return total;
}
const rowHeights = (layout: SemanticLayout): string =>
  JSON.stringify(
    layout.pages.map((page) =>
      page.fragments
        .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table')
        .map((fragment) => fragment.rows.map((placed) => [placed.id, placed.box.height]))
    )
  );

interface Burst {
  /** Edits whose row heights changed. */
  readonly grew: number;
}

/**
 * Type into `rowIndex`'s middle cell one character at a time. Every layout of the retained session
 * must equal a cold layout of the reparsed part.
 */
function typeBurst(start: OoxmlPart, rowIndex: number, name: string, text = WRAPPING): Burst {
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache();
  const paragraphId = paragraphAt(start, rowIndex, 1);
  const offset = `${name}c1`.length;
  let part = start;
  let previous = lay(part, 15, { session, cache });
  let grew = 0;
  for (const [index, character] of [...text].entries()) {
    const edit = applyTreeOp(part, {
      op: 'insertText',
      paragraphId,
      offset: offset + index,
      text: character,
    });
    if (!edit.ok) throw Error(edit.reason);
    part = edit.part;
    const updated = lay(part, 15, { session, cache });
    const cold = lay(reparsed(part));
    expect(updated.pages).toEqual(cold.pages);
    if (rowHeights(previous) !== rowHeights(cold)) {
      grew += 1;
    }
    previous = updated;
  }
  return { grew };
}

test('the last row of a page grows, and the next row still starts the next page', () => {
  const part = load(autofit([...bodyRows(), tallRow(), ...tail]));
  const burst = typeBurst(part, 8, 'r8');
  expect(burst.grew).toBe(1);
});

test('repeated header rows above the grown page keep their geometry', () => {
  const header = row('h', '<w:tblHeader/>');
  const part = load(autofit([header, ...bodyRows(8), tallRow(), ...tail, ...tail]));
  const burst = typeBurst(part, 8, 'r7');
  expect(burst.grew).toBe(1);
});

test('an exact-height next row also keeps its page', () => {
  const exact = tallRow('<w:trHeight w:val="850" w:hRule="exact"/>');
  const burst = typeBurst(load(autofit([...bodyRows(), exact, ...tail])), 8, 'r8');
  expect(burst.grew).toBe(1);
});

test('a row that would overflow the page', () => {
  // Eleven rows leave 10pt below the last one: a second line needs 14.
  const part = load(autofit([...bodyRows(11), tallRow(), ...tail]));
  const burst = typeBurst(part, 10, 'r10');
  expect(burst.grew).toBeGreaterThan(0);
});

test('only the first of two growth steps fits the room the page leaves', () => {
  // Ten rows leave 24.5pt: the first added line fits, the second needs 28.
  const part = load(autofit([...bodyRows(10), tallRow(), ...tail]));
  const burst = typeBurst(part, 9, 'r9', `${WRAPPING} and still more text that wraps`);
  expect(burst.grew).toBeGreaterThan(1);
});

test('a next row that splits onto the page', () => {
  // A splittable tall row starts in the room the page leaves, so the grown row is not last.
  const part = load(autofit([...bodyRows(), tallRow(''), ...tail]));
  const burst = typeBurst(part, 8, 'r8');
  expect(burst.grew).toBeGreaterThan(0);
});

test('a row kept with the grown row', () => {
  const part = load(
    autofit([...bodyRows(7), row('r7', '', '<w:keepNext/>'), row('r8'), tallRow(), ...tail])
  );
  const burst = typeBurst(part, 8, 'r8');
  expect(burst.grew).toBe(1);
});

test('a row grows at the end of a table with text below it', () => {
  const part = load(autofit([...bodyRows(), tallRow(), ...tail.slice(0, 1)]) + p('after'));
  const burst = typeBurst(part, 10, 't0');
  expect(burst.grew).toBeGreaterThan(0);
});

test('a row grows in a table between two paragraphs', () => {
  const part = load(p('before') + autofit([...bodyRows(8), tallRow(), ...tail]) + p('after'));
  const burst = typeBurst(part, 7, 'r7');
  expect(burst.grew).toBe(1);
});
