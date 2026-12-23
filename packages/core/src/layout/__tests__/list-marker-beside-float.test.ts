// Beside a float at the start of its lines, a list keeps its shape: the number stands next to
// the float, and the text keeps its distance from the number on every line.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../../store/index.ts';
import { buildNumberingIndex } from '../numbering-index.ts';
import { paragraphFragmentsOf } from '../semantic-records.ts';
import { layoutUnderFloat, loadBody, squareWrapZone, W } from './float-over-table-harness.ts';

function numbering(align: 'left' | 'right') {
  const read = readOoxmlPart(
    `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">` +
      `<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="${align}"/>` +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>',
    { name: '/word/numbering.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  return buildNumberingIndex(read.part.root);
}

const LONG = Array.from({ length: 30 }, () => 'word').join(' ');

function items(zone: { left: number; width: number } | null, properties = '', align = 'left') {
  const item = (text: string) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${properties}</w:pPr>` +
    `${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
  const source = loadBody('<w:p><w:r><w:t>Lead</w:t></w:r></w:p>' + item(LONG) + item(''));
  const zones = zone
    ? [
        squareWrapZone({
          anchorParagraphId: '/word/document.xml#0.0.0',
          top: 14,
          height: 200,
          contentWidth: 400,
          ...zone,
        }),
      ]
    : [];
  const geometry = {
    width: 400,
    height: 400,
    margin: { top: 0, bottom: 0, left: 0, right: 0 },
  };
  const layout = layoutUnderFloat(source, new Map([[0, zones]]), geometry, {
    numberingIndex: numbering(align as 'left' | 'right'),
  });
  return [...paragraphFragmentsOf(layout.pages[0]!)]
    .filter(({ marker }) => marker)
    .map(({ marker, lines }) => ({
      marker: marker!.box.x,
      markerEnd: marker!.box.x + marker!.box.width,
      starts: lines.map((line) => line.spans[0]?.box.x),
    }));
}

test('the number stands beside the picture, and every line keeps its distance from it', () => {
  const [plain] = items(null);
  expect(plain!.marker).toBe(18);
  expect(new Set(plain!.starts)).toEqual(new Set([36]));
  const [long, empty] = items({ left: 0, width: 120 });
  expect(long!.marker).toBe(120);
  expect(long!.starts.length).toBeGreaterThan(1);
  expect(new Set(long!.starts)).toEqual(new Set([138]));
  // An item without text shows its number too.
  expect(empty!.marker).toBe(120);
});

test('a right-aligned number does not reach into the picture', () => {
  const [long] = items({ left: 0, width: 120 }, '', 'right');
  expect(long!.marker).toBeGreaterThanOrEqual(120);
  expect(long!.markerEnd).toBeLessThan(long!.starts[0]!);
});

test('a picture that ends before the number, or stands right of the text, moves nothing', () => {
  expect(items({ left: 0, width: 10 })[0]!.marker).toBe(18);
  const [right] = items({ left: 300, width: 100 });
  expect(right!.marker).toBe(18);
  expect(new Set(right!.starts)).toEqual(new Set([36]));
});

test('in a right-to-left list the number stands left of a picture at the right margin', () => {
  const [long] = items({ left: 280, width: 120 }, '<w:bidi/>');
  expect(long!.markerEnd).toBeLessThanOrEqual(280.001);
  expect(long!.markerEnd).toBeGreaterThan(260);
});
