// Phonetic guides stand above their base text, on its line.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { layoutSemanticDocument } from '../index.ts';
import type { LineRecord } from '../semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// Each letter is as wide as its size says: 6 pt at 12 pt, and 3 pt at 6 pt.
const measurer = createFixedMeasurer(6, 14);
const size = (halfPoints: number) => `<w:rPr><w:sz w:val="${halfPoints}"/></w:rPr>`;
const run = (text: string, halfPoints = 24) =>
  `<w:r>${size(halfPoints)}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const guided = (base: string, guide: string, align = 'center', raise = 24) =>
  `<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="${align}"/><w:hps w:val="12"/><w:hpsRaise w:val="${raise}"/></w:rubyPr><w:rt>${run(guide, 12)}</w:rt><w:rubyBase>${run(base)}</w:rubyBase></w:ruby></w:r>`;

function linesOf(content: string, width = 400): readonly LineRecord[] {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body><w:p>${content}</w:p><w:sectPr><w:pgSz w:w="${width * 20}" w:h="16000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const { pages } = layoutSemanticDocument(read.part, 1, { measurer });
  return pages.flatMap(({ fragments }) =>
    fragments.flatMap((block) => (block.kind === 'paragraph' ? block.lines : []))
  );
}
const textOf = ({ spans }: LineRecord) => spans.map(({ text }) => text).join('');
const rightOf = ({ spans }: LineRecord) => {
  const { x, width } = spans.at(-1)!.box;
  return x + width;
};
/** The guides of a line: their text and where they start and end on it. */
const guidesOf = ({ spans }: LineRecord) =>
  spans.flatMap(({ guided: own, box }) =>
    (own?.guide.parts ?? []).map(
      ({ text, x, width }) => [text, box.x + x, box.x + x + width] as const
    )
  );

test('a guide takes no text of the line, and the line grows for it', () => {
  const [plain] = linesOf(run('ab') + run('CD') + run('ef'));
  const [line] = linesOf(run('ab') + guided('CD', 'xy') + run('ef'));
  expect(textOf(line!)).toBe('abCDef');
  expect(rightOf(line!)).toBeCloseTo(rightOf(plain!), 6);
  const [[text, from, to]] = guidesOf(line!) as [readonly [string, number, number]];
  const base = line!.spans.filter(({ range }) => range.start >= 2 && range.end <= 4);
  expect(text).toBe('xy');
  // In the middle over its base.
  expect((from + to) / 2).toBeCloseTo((base[0]!.box.x + rightOf({ ...line!, spans: base })) / 2, 6);
  // The guide stands 12 pt up. What it has above that is the new ascent of the line.
  const [part] = base[0]!.guided!.guide.parts;
  expect(line!.baseline).toBeCloseTo(12 + part!.ascent, 6);
  expect(line!.box.height - line!.baseline).toBeCloseTo(plain!.box.height - plain!.baseline, 6);
  const [low] = linesOf(run('ab') + guided('CD', 'xy', 'center', 2) + run('ef'));
  expect(low!.box.height).toBeCloseTo(plain!.box.height, 6);
});

test('a guide wider than its base gives the base its room', () => {
  const [plain] = linesOf(run('abCDef'));
  const wide = (align: string) =>
    linesOf(run('ab') + guided('CD', 'uvwxyz', align) + run('ef'))[0]!;
  const letter = rightOf(plain!) / 6;
  for (const align of ['center', 'left', 'right', 'distributeLetter', 'distributeSpace']) {
    const line = wide(align);
    const [[, from, to]] = guidesOf(line) as [readonly [string, number, number]];
    // Six small letters are as wide as three large ones, so the line has one more.
    expect([from, to]).toEqual([expect.closeTo(2 * letter, 6), expect.closeTo(5 * letter, 6)]);
    expect(rightOf(line)).toBeCloseTo(7 * letter, 6);
    const first = line.spans.find(({ guided: own }) => own)!.box.x - 2 * letter;
    const room = { center: 0.5, right: 1, distributeSpace: 0.25 }[align] ?? 0;
    expect(first).toBeCloseTo(room * letter, 6);
  }
});

test('base text and guide go to the next line together', () => {
  const letter = rightOf(linesOf(run('abcdef'))[0]!) / 6;
  const lines = linesOf(run('aaaa ') + guided('C D', 'xyz') + run(' bb'), 7 * letter);
  expect(lines.map(textOf)).toEqual(['aaaa ', 'C D bb']);
  expect(lines.map((line) => guidesOf(line).length)).toEqual([0, 1]);
});

test('a base text longer than a line has its guide where it starts', () => {
  const letter = rightOf(linesOf(run('abcdef'))[0]!) / 6;
  const lines = linesOf(guided('aaaa bbbb cccc', 'xy'), 5 * letter);
  expect(lines.length).toBeGreaterThan(1);
  expect(lines.map((line) => guidesOf(line).map(([text, from]) => [text, from]))).toEqual([
    [['xy', 0]],
    ...lines.slice(1).map(() => []),
  ]);
});
