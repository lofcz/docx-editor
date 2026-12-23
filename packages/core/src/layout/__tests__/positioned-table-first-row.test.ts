// The first row of a positioned table (`w:tblpPr`, ECMA-376 Part 1, 17.4.57) does not stand alone at
// the foot of a page. In the documents that Word saved, 45 tables of two rows moved to the next page
// as a whole (`w:lastRenderedPageBreak` opens the first row), and none was broken between its rows.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text = '') =>
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>' +
  `${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
/** Rows of one line, or of as many as `lines` says for them. */
const table = (rows: number, headers = 0, lines: Readonly<Record<number, number>> = {}) =>
  '<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"/>' +
  '<w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>' +
  Array.from(
    { length: rows },
    (_, at) =>
      `<w:tr>${at < headers ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}<w:tc>${p(`R${at + 1}`).repeat(lines[at + 1] ?? 1)}</w:tc></w:tr>`
  ).join('') +
  '</w:tbl>';

/** The rows of the table on each page. A page of 648pt holds 54 lines. */
function rowsBelow(above: number, positioned: string): string[] {
  const body = Array.from({ length: above }, () => p('text')).join('') + positioned + p('after');
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const { pages } = layoutSemanticDocument(read.part, 0, {
    measurer: createFixedMeasurer(6, 12),
    compatibilityMode: 15,
  });
  return pages.map(({ fragments }) =>
    fragments
      .flatMap((block) => (block.kind === 'table' ? block.rows : []))
      .map(({ rowIndex, isHeaderRepeat }) => `${isHeaderRepeat ? 'again ' : ''}R${rowIndex + 1}`)
      .join(' ')
  );
}

test('a table of two rows moves whole when only the first has room', () => {
  expect(rowsBelow(51, table(2))).toEqual(['R1 R2', '']);
  expect(rowsBelow(52, table(2))).toEqual(['', 'R1 R2']);
});

test('a longer table breaks below its second row or a later one', () => {
  expect(rowsBelow(50, table(6))).toEqual(['R1 R2 R3', 'R4 R5 R6']);
  expect(rowsBelow(51, table(6))).toEqual(['R1 R2', 'R3 R4 R5 R6']);
  expect(rowsBelow(52, table(6))).toEqual(['', 'R1 R2 R3 R4 R5 R6']);
});

test('a header row and one more row stand above the break', () => {
  expect(rowsBelow(51, table(6, 1))).toEqual(['R1 R2', 'again R1 R3 R4 R5 R6']);
  expect(rowsBelow(52, table(6, 1))).toEqual(['', 'R1 R2 R3 R4 R5 R6']);
});

test('a first row that has no room as a whole splits where it stands', () => {
  expect(rowsBelow(50, table(2, 0, { 1: 8 }))).toEqual(['R1', 'R1 R2']);
});

test('one row alone still breaks at its lines, and a table taller than a page at its first row', () => {
  expect(rowsBelow(50, table(1, 0, { 1: 8 }))).toEqual(['R1', 'R1']);
  expect(rowsBelow(52, table(60))[0]).toBe('R1');
});
