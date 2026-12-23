// Browsers without `Intl.Segmenter` cut text by the engine's own rules. For the text of our
// documents both have to agree, or a caret would stop inside a letter.

import { afterEach, describe, expect, test } from 'bun:test';
import {
  backspaceBoundary,
  resetGraphemeBoundary,
  segmentGraphemes,
} from '../../layout/grapheme.ts';
import { caseLetters } from '../../editor/selection-case-text.ts';
import { differingRange } from '../../editor/grapheme-diff.ts';
import { utf16OffsetToGrapheme } from '../../binding/grapheme.ts';
import {
  isIntlSegmenterAvailable,
  textSegmenter,
  type TextGranularity,
} from '../package/text-segments.ts';

const intl = Intl as unknown as { Segmenter?: unknown };
const known = intl.Segmenter;
function without<T>(run: () => T): T {
  intl.Segmenter = undefined;
  resetGraphemeBoundary();
  try {
    expect(isIntlSegmenterAvailable()).toBe(false);
    return run();
  } finally {
    intl.Segmenter = known;
    resetGraphemeBoundary();
  }
}
afterEach(() => {
  intl.Segmenter = known;
  resetGraphemeBoundary();
});

const CZECH = 'Příliš žluťoučký kůň úpěl ďábelské ódy.';
const TEXTS = [
  CZECH,
  CZECH.normalize('NFD'),
  'Zażółć gęślą jaźń. Ľúbozvučný ďateľ?',
  'Řekl: „Přijď ve 14 hodin!“ A odešel…',
  '👩🏽‍🏫 učí 👨‍👩‍👧‍👦, 🇨🇿🇸🇰🇵🇱 a 1️⃣ ❤️ 👍🏿',
  '🏴󠁧󠁢󠁥󠁮󠁧󠁿 vlajka 🇨🇿🇸',
  'řádek\r\ndalší\n\nkonec\t.',
  'á\u0301\u0323 \u0301sám',
  'l’eau d\'or 3 x 4 = 12',
  '',
];
const cut = (granularity: TextGranularity, text: string) =>
  [...textSegmenter(granularity).segment(text)].map(({ segment, index, isWordLike }) =>
    granularity === 'word' ? [index, segment, isWordLike] : [index, segment]
  );

describe('text without Intl.Segmenter', () => {
  for (const [at, text] of TEXTS.entries())
    test(`letters of text ${at} are the same`, () => {
      expect(without(() => cut('grapheme', text))).toEqual(cut('grapheme', text));
    });

  test('words are the same', () => {
    for (const text of TEXTS) {
      const words = (list: ReturnType<typeof cut>) => list.filter(([, , word]) => word);
      expect(words(without(() => cut('word', text)))).toEqual(words(cut('word', text)));
    }
  });

  test('sentences are the same', () => {
    for (const text of [
      CZECH,
      'První věta. Druhá věta! Třetí?',
      'Řekl: „Přijď ve 14 hodin!“ A odešel…',
      'Je jich 3.5 tisíce, např. tady. Konec.',
      'Bez tečky',
    ])
      expect(without(() => cut('sentence', text))).toEqual(cut('sentence', text));
  });

  test('the parts cover the text', () => {
    for (const text of TEXTS)
      for (const granularity of ['grapheme', 'word', 'sentence'] as const)
        expect(
          without(() => cut(granularity, text))
            .map(([, segment]) => segment)
            .join('')
        ).toBe(text);
  });

  test('caret, Backspace, changes of case and fixes keep letters whole', () => {
    without(() => {
      const accent = 'ko\u0301d';
      expect(segmentGraphemes(accent).map(({ text }) => text)).toEqual(['k', 'o\u0301', 'd']);
      expect(utf16OffsetToGrapheme(accent, 3)).toBe(2);
      expect(backspaceBoundary('ano 👩🏽‍🏫', 'ano 👩🏽‍🏫'.length)).toBe(4);
      expect(differingRange('cafe\u0301', 'cafe\u0300')).toEqual({
        from: 3,
        to: 5,
        text: 'e\u0300',
      });
      const text = 'žlutý kůň. další';
      const spans = [{ acceptedStart: 0, length: text.length, lang: 'cs' }];
      const apply = (mode: 'uppercase' | 'capitalizeWords' | 'sentence') =>
        caseLetters(text, 0, text.length, mode, spans as never)!.reduceRight(
          (now, change) => now.slice(0, change.start) + change.text + now.slice(change.end),
          text
        );
      expect(apply('uppercase')).toBe('ŽLUTÝ KŮŇ. DALŠÍ');
      expect(apply('capitalizeWords')).toBe('Žlutý Kůň. Další');
    });
  });

  test('a long run of joiners takes no more than one look at each', () => {
    const text = '👩' + '\u200D'.repeat(50_000) + 'a';
    expect(without(() => cut('grapheme', text)).length).toBe(2);
  });
});
