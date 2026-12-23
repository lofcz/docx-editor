// A positioned table measures from its anchor text (`w:tblpPr` `w:tblpY` with `vertAnchor="text"`,
// ECMA-376 Part 1, 17.4.57). When a picture of an earlier paragraph leaves that text no room beside
// it, the text starts below the picture, and the table keeps its distance to the text there.

import { expect, test } from 'bun:test';
import {
  paragraph,
  picture,
  pictureDocument,
  words,
} from '../flow/fill/floats/__tests__/float-stories.ts';
import { layoutSemanticDocument } from '../index.ts';

const TABLE_Y = 40;
const TABLE =
  `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="1" w:tblpY="${TABLE_Y * 20}"/>` +
  '<w:tblW w:w="3600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
  '<w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';

/** The tops of the anchor text and of the table, on a page with a picture anchored above them. */
function tops({
  x = 0,
  y = 0,
  width,
  height,
}: { x?: number } & Record<'y' | 'width' | 'height', number>) {
  const wide = picture(1, { wrap: 'square', from: 'paragraph', x, y, width, height });
  const { part, options } = pictureDocument(
    paragraph(wide + '<w:r><w:t>a</w:t></w:r>') + TABLE + paragraph(words(1)) + paragraph(words(1)),
    15
  );
  const { pages } = layoutSemanticDocument(part, 1, options);
  const { fragments } = pages[0]!;
  const table = fragments.find((block) => block.kind === 'table')!;
  const text = fragments.flatMap((block) => (block.kind === 'paragraph' ? [block.lines[0]!] : []));
  return { text: text[1]!.box.y, table: table.box.y };
}

test('the table stands below the text that a picture moved down', () => {
  const { text, table } = tops({ y: 13, width: 280, height: 60 });
  expect(text).toBeCloseTo(73, 1);
  expect(table - text).toBeCloseTo(TABLE_Y, 1);
});

test('a picture beside or below the table leaves the text above it', () => {
  for (const place of [
    { x: 200, y: 0, width: 80, height: 90 },
    { y: 150, width: 100, height: 30 },
  ]) {
    const { text, table } = tops(place);
    expect(text).toBeLessThan(20);
    expect(table - text).toBeCloseTo(TABLE_Y, 1);
  }
});
