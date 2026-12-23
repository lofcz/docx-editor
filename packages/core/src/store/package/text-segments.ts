// Letters, words and sentences of a text, the same way everywhere in the engine.
//
// `Intl.Segmenter` cuts them. Firefox before 125 has none, and that is the last browser for some
// older computers, so the rules for European text and emoji stand here for it.

export type TextGranularity = 'grapheme' | 'word' | 'sentence';

export interface TextSegment {
  readonly segment: string;
  /** UTF-16 offset of the segment in the text. */
  readonly index: number;
  /** For words: false for the spaces and signs between them. */
  readonly isWordLike?: boolean | undefined;
}

export interface TextSegmenter {
  segment(text: string): Iterable<TextSegment>;
}

type IntlSegmenter = new (
  locale: string,
  options: { granularity: TextGranularity }
) => TextSegmenter;

const intlSegmenter = (): IntlSegmenter | undefined =>
  typeof Intl === 'undefined'
    ? undefined
    : (Intl as unknown as { Segmenter?: IntlSegmenter }).Segmenter;

export function isIntlSegmenterAvailable(): boolean {
  return typeof intlSegmenter() === 'function';
}

// Marks and accents, joiners, skin tones, halfwidth voice marks and the tags of regional flags.
const EXTEND = '[\\p{M}\\p{Emoji_Modifier}\\u200C\\u200D\\uFF9E\\uFF9F\\u{E0020}-\\u{E007F}]*';
/** The clusters of UAX #29 that European text and emoji need: line ends, flags, emoji, letters. */
const GRAPHEME = new RegExp(
  '\\r\\n|[\\p{Cc}\\u2028\\u2029]|\\p{Regional_Indicator}{2}' +
    EXTEND +
    '|\\p{Extended_Pictographic}(?:' +
    EXTEND +
    '\\u200D\\p{Extended_Pictographic})*' +
    EXTEND +
    '|[^]' +
    EXTEND,
  'gu'
);
/** An apostrophe between letters belongs to the word. */
const WORD = /([\p{L}\p{N}][\p{L}\p{N}\p{M}]*(?:['’]\p{L}[\p{L}\p{N}\p{M}]*)*)|[^]\p{M}*/gu;
/** Closing quotes and brackets stay with the sentence. A small letter goes on with it. */
const SENTENCE_END = /[.!?…]+[\p{Pe}\p{Pf}\p{Pi}"']*(?:\s+(?![\p{Ll}\s])|$)|[。！？]+|\n+/gu;

function* matches(pattern: RegExp, text: string, words: boolean): Iterable<TextSegment> {
  for (const match of text.matchAll(pattern)) {
    const [segment, word] = match;
    yield words
      ? { segment, index: match.index!, isWordLike: word !== undefined }
      : { segment, index: match.index! };
  }
}

function* sentences(text: string): Iterable<TextSegment> {
  let index = 0;
  for (const match of text.matchAll(SENTENCE_END)) {
    const end = match.index! + match[0].length;
    yield { segment: text.slice(index, end), index };
    index = end;
  }
  if (index < text.length) yield { segment: text.slice(index), index };
}

const own: Readonly<Record<TextGranularity, TextSegmenter>> = {
  grapheme: { segment: (text) => matches(GRAPHEME, text, false) },
  word: { segment: (text) => matches(WORD, text, true) },
  sentence: { segment: sentences },
};

const native = new Map<string, TextSegmenter>();

/** Cuts text into letters, words or sentences. The default locale gives every reader the same. */
export function textSegmenter(granularity: TextGranularity, locale = 'und'): TextSegmenter {
  const Segmenter = intlSegmenter();
  if (!Segmenter) return own[granularity];
  const key = `${granularity} ${locale}`;
  let known = native.get(key);
  if (!known) native.set(key, (known = new Segmenter(locale, { granularity })));
  return known;
}

/** The offsets where a letter of `text` starts, and its end. */
export function graphemeStarts(text: string): ReadonlySet<number> {
  const starts = new Set([text.length]);
  for (const { index } of textSegmenter('grapheme').segment(text)) starts.add(index);
  return starts;
}
