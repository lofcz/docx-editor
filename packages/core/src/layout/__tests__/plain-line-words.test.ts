// The words of a line of plain text take a short path (`plain-line-words.ts`), also over the end of
// the line. A float far below the paragraph turns that path off and moves nothing, so both must
// give one result.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import type { ExclusionZone } from '../drawing-exclusion.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { breakParagraph } from '../paragraph-flow.ts';
import { plainWordsEnd } from '../plain-line-words.ts';
import { DEFAULT_RUN_STYLE } from '../run-style.ts';
import { JUSTIFIED_SPACE_SHRINK } from '../space-shrink-rule.ts';
import type { TextMeasurer } from '../semantic-records.ts';
import { randomFrom } from '../flow/__tests__/toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WORDS =
  'hodina a Žák AVE Turn 30 3,5 popisuje slovo. (tak) self-made x – ř wavy, Wy. 50% 1. ! mm nejnepravděpodobnějšího'.split(
    ' '
  );
const fixed = createFixedMeasurer(6, 14);
/** Letters of several widths, and pairs that kern. */
const measurer: TextMeasurer = {
  ...fixed,
  measure: (text, style) =>
    [...text].reduce(
      (sum, char, at) =>
        sum +
        (/[ijl.,!| ]/.test(char) ? 2.7 : /[mw]/i.test(char) ? 8.3 : 5.4) -
        (char === ' ' && /[AVTW]/.test(text[at + 1] ?? '') ? 0.6 : 0),
      0
    ) *
      (style.fontSizePt / 11) +
    text.length * style.characterSpacingPt,
};
const bounds = { x: 0, y: 100_000, width: 10, height: 10 };
const none = { top: 0, right: 0, bottom: 0, left: 0 };
const farFloat: ExclusionZone = {
  drawingNodeId: 'far',
  anchorParagraphId: 'other',
  anchorModelStart: 0,
  sourceOrder: 0,
  paintLayer: 'inFront',
  relativeHeight: 0,
  allowOverlap: true,
  columnIndex: 0,
  y: bounds.y,
  verticalBand: bounds,
  input: {
    mode: 'square',
    contentBounds: bounds,
    polygon: null,
    clipPolygon: null,
    wrapDistances: none,
    effectInsets: none,
    textSide: 'bothSides',
    contentLeft: 0,
    contentRight: 1000,
  },
};

function paragraph(seed: number) {
  const random = randomFrom(seed);
  const runs = Array.from({ length: 1 + random(4) }, () => {
    const text = Array.from(
      { length: 1 + random(50) },
      () => WORDS[random(WORDS.length)]! + (random(12) === 0 ? '  ' : ' ')
    ).join('');
    const size = random(3) === 0 ? `<w:sz w:val="${16 + random(20)}"/>` : '';
    const properties = `${random(4) === 0 ? '<w:caps/>' : ''}${random(3) === 0 ? '<w:spacing w:val="15"/>' : ''}${random(2) === 0 ? '<w:kern w:val="12"/>' : ''}${size}`;
    return `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  }).join('');
  const read = readOoxmlPart(`<w:p xmlns:w="${W}">${runs}</w:p>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part.root;
}

const FLOWS = {
  'with spaces of one width': { justified: false },
  'with spaces that can stretch': {},
  'with spaces that shrink': { justified: true, spaceShrink: JUSTIFIED_SPACE_SHRINK },
};

test.each(Object.entries(FLOWS))(
  'a line %s has every word where the full rules place it',
  (_, flow) => {
    for (let seed = 1; seed <= 200; seed += 1) {
      const root = paragraph(seed);
      const lines = (zones: readonly ExclusionZone[]) =>
        breakParagraph(
          root,
          'p',
          0,
          (seed % 4 === 0 ? 40 : 180) + (seed % 9) * 23,
          measurer,
          undefined,
          null,
          [],
          undefined,
          undefined,
          undefined,
          {
            ...flow,
            pageExclusionZones: zones,
            firstLineOffset: (seed % 3) * 9,
          }
        ).map(({ start, end, width, height, baseline, spans }) => ({
          line: [start, end, ...[width, height, baseline].map((value) => value.toFixed(6))],
          spans: spans.map(({ text, range, box, lineEndWhitespace }) =>
            [
              text,
              range.start,
              range.end,
              box.x.toFixed(6),
              box.width.toFixed(6),
              lineEndWhitespace,
            ].join('|')
          ),
        }));
      expect({ seed, lines: lines([]) }).toEqual({ seed, lines: lines([farFloat]) });
    }
  }
);

test('a line of plain words has one span, made once', () => {
  const words = Array.from({ length: 60 }, (_, at) => `slovo${at} `).join('');
  const read = readOoxmlPart(
    `<w:p xmlns:w="${W}"><w:r><w:t xml:space="preserve">${words}konec</w:t></w:r></w:p>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const { root } = read.part;
  const flow = { justified: false };
  let asked = 0;
  const counting: TextMeasurer = {
    ...measurer,
    measure: (text, style) => ((asked += 1), measurer.measure(text, style)),
    measureParts: (text, start, ends, style) =>
      ends.map((end, at) => measurer.measure(text.slice(ends[at - 1] ?? start, end), style)),
  };
  const lines = breakParagraph(
    root,
    'p',
    0,
    200,
    counting,
    undefined,
    null,
    [],
    undefined,
    undefined,
    undefined,
    flow
  );
  expect(lines.length).toBeGreaterThan(10);
  for (const { spans } of lines.slice(0, -1)) expect(spans).toHaveLength(1);
  // The word that crosses each line's end is measured once more, without its space.
  expect(asked).toBeLessThan(lines.length * 2 + 10);
});

test('only plain text of the document takes the short path', () => {
  const piece = (text: string, more = {}) => ({
    text,
    start: 0,
    end: text.length,
    style: DEFAULT_RUN_STYLE,
    props: [],
    ...more,
  });
  // Up to the last word: what ends the piece belongs to the full rules.
  expect(plainWordsEnd(piece('jedna dva tři '))).toBe('jedna dva '.length);
  for (const text of [
    'jedna\u00a0dva tři',
    'jedna dva 日本 tři',
    'jedna dva\ttři čtyři',
    'co\u00adop dva tři',
  ])
    expect(plainWordsEnd(piece(text))).toBe(0);
  expect(plainWordsEnd(piece('jedna dva tři', { projected: true }))).toBe(0);
  expect(plainWordsEnd(piece('jedna dva tři', { measureText: 'x' }))).toBe(0);
});
