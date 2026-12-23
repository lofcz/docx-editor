// A table positioned against the page (`w:tblpPr`, ECMA-376 Part 1, 17.4.57) breaks at the bottom
// margin. Whether it reaches there is asked at the widths that its autofit columns get
// (`w:tblLayout`, 17.4.52), not at those of its grid. Rows at the grid's widths can take fewer lines,
// and then the table stayed whole and ran off its page.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string): string =>
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>' +
  `<w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (width: number, text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;

/** Text that fits one line of the first column in the grid, beside a word that needs its room. */
const row = (at: number): string =>
  `<w:tr>${cell(6000, `${at} words of text in a row of this table`)}${cell(3360, 'W'.repeat(at === 0 ? 50 : 1))}</w:tr>`;

function pagesOf(rows: number, anchor: string) {
  const body =
    `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="${anchor}" w:horzAnchor="margin" w:tblpY="1"/>` +
    '<w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="3360"/></w:tblGrid>' +
    Array.from({ length: rows }, (_, at) => row(at)).join('') +
    `</w:tbl>${p('after')}`;
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return layoutSemanticDocument(read.part, 0, {
    measurer: createFixedMeasurer(6, 12),
    compatibilityMode: 15,
  }).pages;
}

for (const anchor of ['margin', 'page'])
  test(`an autofit table against the ${anchor} breaks where its rows reach the bottom margin`, () => {
    const pages = pagesOf(40, anchor);
    const parts = pages.map(({ fragments, contentBox }) => ({
      room: contentBox.height,
      rows: fragments.flatMap((block) => (block.kind === 'table' ? block.rows : [])),
    }));
    // The first column gave room to the word beside it: its text takes two lines.
    expect(parts[0]!.rows[1]!.box.height).toBeGreaterThan(20);
    for (const { rows, room } of parts)
      for (const { box } of rows) expect(box.y + box.height).toBeLessThanOrEqual(room + 0.01);
    expect(parts.flatMap(({ rows }) => rows.map(({ rowIndex }) => rowIndex))).toEqual(
      Array.from({ length: 40 }, (_, at) => at)
    );
    expect(parts.length).toBeGreaterThan(1);
  });
