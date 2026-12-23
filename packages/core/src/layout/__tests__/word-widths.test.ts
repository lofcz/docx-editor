// The widths that a line breaker asks for many words at once are those of each word alone.
import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  DEFAULT_RUN_STYLE,
  FontResolutionError,
  HARFBUZZ_SHAPING_LIBRARY,
  createFixedMeasurer,
  createFontResourceSnapshot,
  createHarfBuzzTextShaper,
  createShapedMeasurer,
  harfBuzzFontValidator,
  initializeHarfBuzz,
  sha256FontBytes,
  type ResolvedFont,
  type ResolvedRunStyle,
  type TextShaper,
} from '../index.ts';

const ASSETS = join(import.meta.dir, '../../../../fonts/assets');

function fontOf(file: string): ResolvedFont {
  const bytes = new Uint8Array(readFileSync(join(ASSETS, file)));
  const request = { family: file, weight: 400, style: 'normal' as const };
  const font = createFontResourceSnapshot({
    epoch: 1,
    maxFontBytes: 4_000_000,
    resources: [{ request, id: file, bytes, hash: sha256FontBytes(bytes), faceIndex: 0 }],
    validateFont: harfBuzzFontValidator,
  }).resolve(request);
  if (font instanceof FontResolutionError) throw font;
  return font;
}

const measurerOver = (shaper: TextShaper, font: ResolvedFont) =>
  createShapedMeasurer({
    shaper,
    resolveFont: () => font,
    fallback: createFixedMeasurer(6, 14),
    shapingLibrary: HARFBUZZ_SHAPING_LIBRARY,
    unicodeDataVersion: '15.1',
  });

const TEXT =
  'Žáci fidžijské office vlaky – 1 234,50 Kč (AVATAR, To. "Wäre") jih/jiný 17:05 efekt fjord a a ' +
  'příliš žluťoučký kůň úpěl ďábelské ódy, Ťuhýk: 1/2 x 3 = 1,5; Tj. V. Yv LT r. f. ij ';
const ENDS = [...TEXT.matchAll(/ /g)].map(({ index }) => index + 1);

const style = (change: Partial<ResolvedRunStyle>): ResolvedRunStyle => ({
  ...DEFAULT_RUN_STYLE,
  fontSizePt: 11.5,
  ...change,
});
const STYLES: Record<string, ResolvedRunStyle> = {
  plain: style({}),
  kerned: style({ kerningMinPt: 1 }),
  spaced: style({ characterSpacingPt: 0.3, horizontalScalePercent: 90 }),
  raised: style({ verticalAlign: 'superscript' }),
};

beforeAll(async () => {
  await initializeHarfBuzz();
});

describe('the widths of many words', () => {
  for (const file of [
    'Carlito-Regular.ttf',
    'Caladea-Regular.ttf',
    'LiberationSans-Regular.ttf',
    'TeXGyreAdventor-Regular.otf',
  ])
    test(file, () => {
      const font = fontOf(file);
      const whole = createHarfBuzzTextShaper();
      // Only whole runs: every width is the sum of the glyphs of the word.
      const alone = measurerOver({ shape: (input) => whole.shape(input) }, font);
      for (const [name, own] of Object.entries(STYLES)) {
        const expected = ENDS.map((end, at) =>
          alone.measure(TEXT.slice(ENDS[at - 1] ?? 0, end), own)
        );
        const together = measurerOver(createHarfBuzzTextShaper(), font);
        expect([name, ...Array.from(together.measureParts!(TEXT, 0, ENDS, own))]).toEqual([
          name,
          ...expected,
        ]);
        // The answers stay for a question about one word.
        ENDS.forEach((end, at) => {
          expect(together.measure(TEXT.slice(ENDS[at - 1] ?? 0, end), own)).toBe(expected[at]!);
        });
      }
    });

  test('a text whose characters stand alone is shaped once for each character', () => {
    let calls = 0;
    const shaper = createHarfBuzzTextShaper({
      instrumentation: { onShapeCall: () => (calls += 1) },
    });
    const measurer = measurerOver(shaper, fontOf('LiberationSans-Regular.ttf'));
    const text = Array.from({ length: 400 }, (_, at) => `${at} `).join('');
    const ends = [...text.matchAll(/ /g)].map(({ index }) => index + 1);
    measurer.measureParts!(text, 0, ends, STYLES.plain!);
    expect(calls).toBe(11);
  });

  test('other words are shaped in one call', () => {
    let calls = 0;
    const shaper = createHarfBuzzTextShaper({
      instrumentation: { onShapeCall: () => (calls += 1) },
    });
    const measurer = measurerOver(shaper, fontOf('LiberationSans-Regular.ttf'));
    const words = Array.from({ length: 200 }, (_, at) => `b${at}vo `);
    const text = words.join('');
    const ends = [...text.matchAll(/ /g)].map(({ index }) => index + 1);
    measurer.measureParts!(text, 0, ends, STYLES.kerned!);
    // The characters up to the first one that kerns are asked about, then all words.
    expect(calls).toBe(13);
  });
});

test('no character of the Latin blocks belongs to a script with rules of its own', () => {
  const others =
    /[\p{M}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\p{Script=Yi}\u0590-\uffff]/u;
  for (let unit = 0; unit < 0x250; unit += 1)
    expect(others.test(String.fromCharCode(unit))).toBe(false);
});
