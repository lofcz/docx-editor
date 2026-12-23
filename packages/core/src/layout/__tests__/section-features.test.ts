import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement } from '@docx-editor.dev/core/store';
import { changedRun } from '../block-run.ts';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../index.ts';
import { drainLayoutSteps } from '../layout-steps.ts';
import { sectionFeatures, sectionWraps } from '../section-features.ts';
import type { BlockLayoutOptions } from '../semantic-layout-options.ts';
import { storyBlocks } from '../story-roots.ts';

const run = '<w:r><w:t>text of a paragraph</w:t></w:r>';
const note = '<w:r><w:footnoteReference w:id="2"/></w:r>';
const paragraph = (content = run, properties = '') =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
const table = (properties: string, content: string) =>
  `<w:tbl><w:tblPr>${properties}<w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
const float = '<w:tblpPr w:vertAnchor="text" w:tblpY="1"/>';
const frame = '<w:framePr w:w="1000" w:hSpace="100" w:wrap="around" w:hAnchor="text"/>';

const KINDS = [
  paragraph(),
  paragraph(note),
  paragraph(run, frame),
  table('', paragraph()),
  table('', paragraph(note)),
  table(float, paragraph()),
];

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const partOf = (body: string) => {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
};
const bodiesOf = (body: string) => storyBlocks(partOf(body));
const options: BlockLayoutOptions = {
  measurer: createFixedMeasurer(6, 14),
} as never;
const read = (bodies: readonly OoxmlElement[], given = options) =>
  drainLayoutSteps(sectionFeatures(bodies, given, 400));

test('counts the blocks with each feature', () => {
  expect(read(bodiesOf(KINDS.join('')))).toEqual({
    anchors: 0,
    frames: 1,
    floatingTables: 1,
    notes: 2,
    sectionMarks: 0,
    wraps: 2,
  });
});

test('counts moved on by an edit are the counts of the new list', () => {
  let seed = 11;
  const pick = (limit: number) => (seed = (seed * 48271) % 2147483647) % limit;
  const stock = bodiesOf(Array.from({ length: 60 }, (_, at) => KINDS[at % KINDS.length]).join(''));
  const session = createLayoutSession();
  let bodies: readonly OoxmlElement[] = stock.slice(0, 20);
  for (let step = 0; step < 300; step += 1) {
    const at = pick(bodies.length + 1);
    const taken = pick(3);
    const given = Array.from({ length: pick(3) }, () => stock[pick(stock.length)]!);
    bodies = [...bodies.slice(0, at), ...given, ...bodies.slice(at + taken)];
    expect(read(bodies, { ...options, session })).toEqual(read(bodies));
  }
});

describe('the pass after the last float has gone', () => {
  const lines = Array.from({ length: 12 }, () =>
    paragraph(
      '<w:r><w:t>one two three four five six seven eight nine ten eleven twelve</w:t></w:r>'.repeat(
        3
      )
    )
  );

  test('still settles, and the one after it does not', () => {
    const session = createLayoutSession();
    const plain = bodiesOf(lines.join(''));
    const wraps = (bodies: readonly OoxmlElement[]) =>
      drainLayoutSteps(sectionWraps(bodies, { ...options, session }, 400));
    expect(wraps(plain)).toBe(false);
    expect(wraps([...plain, ...bodiesOf(table(float, paragraph()))])).toBe(true);
    expect(wraps(plain)).toBe(true);
    expect(wraps(plain)).toBe(false);
  });

  test('gives the pages of a first layout', () => {
    const session = createLayoutSession();
    const with_ = [...lines.slice(0, 3), table(float, paragraph()), ...lines.slice(3)].join('');
    const lay = (body: string, kept?: typeof session) =>
      layoutSemanticDocument(partOf(body), 1, {
        measurer: createFixedMeasurer(6, 14),
        ...(kept ? { session: kept } : {}),
      }).pages.map((page) =>
        page.fragments.map(({ box, ...fragment }) => [
          box,
          'lines' in fragment && fragment.lines.map((line) => line.box),
        ])
      );
    lay(with_, session);
    expect(lay(lines.join(''), session)).toEqual(lay(lines.join('')));
    expect(lay(lines.join(''), session)).toEqual(lay(lines.join('')));
  });
});

test('the changed run is the shortest that holds every difference', () => {
  expect(changedRun([1, 2, 3], [1, 2, 3])).toEqual({ from: 3, before: 3, after: 3 });
  expect(changedRun([1, 2, 3], [1, 3])).toEqual({ from: 1, before: 2, after: 1 });
  expect(changedRun([1, 1, 1], [1, 1])).toEqual({ from: 2, before: 3, after: 2 });
  expect(changedRun([1, 2, 3], [1, 2, 3], (block) => block !== 2)).toEqual({
    from: 1,
    before: 2,
    after: 2,
  });
});
