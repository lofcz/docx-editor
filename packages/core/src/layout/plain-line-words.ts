// The words in the middle of a line of plain text.
//
// Only a word at a line's end, or beside a tab, a float or East Asian text, needs the placement
// rules of `breakParagraph`. Between two line ends every word opens where the pen stands, so it
// is measured, checked against the room and recorded, with the same record as any other word.
// A word that does not clearly fit goes back to the caller, which decides about the line's end.

import type { FieldAwarePiece } from './field-pieces.ts';
import { automaticTextSpan } from './cjk-automatic-spacing.ts';
import { fitTextGroupOf } from './fit-text-groups.ts';
import { isFormFieldPlaceholder } from './fixed-width-spaces.ts';
import { isLayoutOwnedPiece } from './layout-owned-piece.ts';
import { pairKern } from './line-end-whitespace.ts';
import { growLineMetrics, isPlainStyle, runLineBox, type PendingLine } from './pending-line.ts';
import { rememberLineEndHang } from './paragraph-hanging-punctuation.ts';
import type { CjkParagraphTypography } from './cjk-typography.ts';
import { isRunKerningEnabled } from './run-kerning.ts';
import { displayText, type ResolvedRunStyle } from './run-style.ts';
import type { StyleSpanRecord, TextMeasurer } from './semantic-records.ts';

/** Latin text whose only break opportunities are its spaces and dashes. */
const PLAIN_TEXT = /^[\u0020-\u007e\u00a1-\u00ac\u00ae-\u024f]+$/;
/** Room that must stay free behind the word. A closer fit is a decision about the line's end. */
const CLEAR_ROOM_PT = 0.01;

const SPACE = 0x20;

/** A character that opens a word after a space whatever stands before it. */
const opensWord = (unit: number): boolean =>
  (unit >= 0x61 && unit <= 0x7a) ||
  (unit >= 0x41 && unit <= 0x5a) ||
  (unit >= 0x30 && unit <= 0x39) ||
  (unit >= 0xc0 && unit <= 0x24f && unit !== 0xd7 && unit !== 0xf7);

/**
 * Where the part of a piece ends that `placePlainWords` may place: behind its last word that
 * other text of the piece follows. 0 when the piece has rules of its own.
 */
export function plainWordsEnd(piece: FieldAwarePiece): number {
  const { text, style } = piece;
  if (
    text.length < 8 ||
    isLayoutOwnedPiece(piece) ||
    piece.measureText !== undefined ||
    piece.fieldAtom ||
    piece.noteSeparator ||
    piece.noteAdvancePt !== undefined ||
    piece.inlineWidget ||
    piece.glyphOffsetPt !== undefined ||
    style.border ||
    fitTextGroupOf(piece) !== undefined ||
    isFormFieldPlaceholder(piece) ||
    !PLAIN_TEXT.test(text)
  )
    return 0;
  return text.trimEnd().lastIndexOf(' ') + 1;
}

/** Words that a line breaker asks about in one step: some lines of text. */
const WORDS_AHEAD = 64;

/** The widths of the words of a piece up to `end`, read some lines ahead of the line in work. */
export class PlainWordWidths {
  private readonly shown: string;
  private first = 0;
  private widths: ArrayLike<number> = [];

  constructor(
    private readonly measurer: TextMeasurer,
    private readonly face: ResolvedRunStyle,
    private readonly text: string,
    private readonly boundaries: readonly number[],
    private readonly end: number
  ) {
    this.shown = displayText(text, face);
  }

  /** The width of the word that ends at `boundaries[index]`. */
  at(index: number): number {
    if (index < this.first || index >= this.first + this.widths.length) this.read(index);
    return this.widths[index - this.first]!;
  }

  private read(index: number): void {
    const { measurer, face, text, shown, boundaries } = this;
    const start = boundaries[index - 1] ?? 0;
    let to = index + 1;
    while (to < index + WORDS_AHEAD && boundaries[to]! <= this.end) to += 1;
    const ends = boundaries.slice(index, to);
    this.first = index;
    // Capital letters can be more characters than the text has.
    this.widths =
      measurer.measureParts && shown.length === text.length
        ? measurer.measureParts(shown, start, ends, face)
        : ends.map((end, at) =>
            measurer.measure(displayText(text.slice(ends[at - 1] ?? start, end), face), face)
          );
  }
}

export interface PlainWordPlace {
  readonly line: PendingLine;
  readonly piece: FieldAwarePiece;
  readonly paragraphId: string;
  /** The style that the piece measures in. */
  readonly face: ResolvedRunStyle;
  readonly widths: PlainWordWidths;
  /** Where the line's width starts. */
  readonly origin: number;
  /** The width that the line may take. */
  readonly room: number;
  readonly measurer: TextMeasurer;
  readonly typography: CjkParagraphTypography;
  /** The words of the line can share a span: no space between them stretches. */
  readonly joins: boolean;
}

export interface PlainWordStart {
  readonly span: number;
  readonly width: number;
  readonly end: number;
  readonly height: number;
  readonly baseline: number;
}

/**
 * Place the words between `boundaries[index]` and `end` that clearly fit on the line. Answers how
 * many boundaries it consumed, and what the line held before the last word it placed.
 */
export function placePlainWords(
  place: PlainWordPlace,
  boundaries: readonly number[],
  index: number,
  end: number
): { readonly count: number; readonly start: PlainWordStart } | null {
  const { line, piece, paragraphId, face, widths, origin, room, measurer, typography } = place;
  const { text } = piece;
  let consumed = boundaries[index - 1] ?? 0;
  // A word of this piece and its space stand on the line before the first one.
  if (consumed < 2 || line.spans.length === 0 || line.end !== piece.start + consumed) return null;
  if (text.charCodeAt(consumed - 2) === SPACE) return null;
  const kerns = isRunKerningEnabled(face);
  if (place.joins && !kerns && isPlainStyle(piece.style))
    return joinedWords(place, boundaries, index, end);
  const measure = (part: string): number => measurer.measure(displayText(part, face), face);
  let start: PlainWordStart | null = null;
  let count = 0;
  for (; index + count < boundaries.length; count += 1) {
    const boundary = boundaries[index + count]!;
    if (
      boundary > end ||
      text.charCodeAt(consumed - 1) !== SPACE ||
      text.charCodeAt(boundary - 1) !== SPACE ||
      !opensWord(text.charCodeAt(consumed))
    )
      break;
    const width = widths.at(index + count);
    if (line.width + width + CLEAR_ROOM_PT > room) break;
    const word = text.slice(consumed, boundary);
    const shown = displayText(word, face);
    const { height, baseline, spans } = line;
    start = { span: spans.length, width: line.width, end: line.end, height, baseline };
    const metrics = measurer.lineMetrics(face, shown);
    if (kerns) {
      const before = text.slice(boundaries[index + count - 2] ?? 0, consumed);
      line.width += pairKern(before, word, face, measure, piece);
    }
    const span = automaticTextSpan(
      piece,
      { paragraphId, start: piece.start + consumed, end: piece.start + boundary },
      word,
      piece.style,
      origin + line.width,
      width,
      metrics.height,
      0,
      false
    );
    rememberLineEndHang(line, span, piece, measurer, false, room, undefined, typography);
    spans.push(span);
    line.width += width;
    growLineMetrics(line, runLineBox(metrics, face));
    line.end = piece.start + boundary;
    consumed = boundary;
  }
  return start && { count, start };
}

/** Whether a span holds words of a plain piece and no mark of its own. */
const isWordOf = (piece: FieldAwarePiece, span: StyleSpanRecord): boolean =>
  span.style === piece.style &&
  span.props === piece.props &&
  span.range.start >= piece.start &&
  !span.guided &&
  !span.lineEndWhitespace &&
  span.caretEdges === undefined &&
  span.text.charCodeAt(0) !== SPACE;

/** As `placePlainWords`: all words but the last share one span, as a carried word takes its own. */
function joinedWords(
  { line, piece, paragraphId, face, widths, origin, room, measurer, typography }: PlainWordPlace,
  boundaries: readonly number[],
  index: number,
  end: number
): { readonly count: number; readonly start: PlainWordStart } | null {
  const { text } = piece;
  const from = boundaries[index - 1]!;
  let last = from;
  let consumed = from;
  let before = line.width;
  let width = line.width;
  let count = 0;
  for (; index + count < boundaries.length; count += 1) {
    const boundary = boundaries[index + count]!;
    if (
      boundary > end ||
      text.charCodeAt(consumed - 1) !== SPACE ||
      text.charCodeAt(boundary - 1) !== SPACE ||
      !opensWord(text.charCodeAt(consumed))
    )
      break;
    const next = width + widths.at(index + count);
    if (next + CLEAR_ROOM_PT > room) break;
    last = consumed;
    consumed = boundary;
    before = width;
    width = next;
  }
  if (count === 0) return null;
  const { spans } = line;
  /** Room for the words from `first` to `behind`; the answer is their height. */
  const grow = (first: number, behind: number): number => {
    const metrics = measurer.lineMetrics(face, displayText(text.slice(first, behind), face));
    growLineMetrics(line, runLineBox(metrics, face));
    return metrics.height;
  };
  const place = (
    first: number,
    behind: number,
    x: number,
    advance: number,
    wordHeight: number
  ): StyleSpanRecord => {
    const span = automaticTextSpan(
      piece,
      { paragraphId, start: piece.start + first, end: piece.start + behind },
      text.slice(first, behind),
      piece.style,
      origin + x,
      advance,
      wordHeight,
      0,
      false
    );
    spans.push(span);
    return span;
  };
  if (last > from) {
    const wordHeight = grow(from, last);
    const word = spans[spans.length - 1]!;
    const { box, range } = word;
    // The word before is one of these words where nothing marks it. It takes them in, as
    // `coalesceIdeographicSpans` would when the line closes.
    if (
      isWordOf(piece, word) &&
      range.end === piece.start + from &&
      box.height === wordHeight &&
      Math.abs(box.x + box.width - origin - line.width) <= 0.01
    )
      spans[spans.length - 1] = {
        ...word,
        range: { paragraphId, start: range.start, end: piece.start + last },
        text: text.slice(range.start - piece.start, last),
        box: { x: box.x, y: box.y, width: box.width + (before - line.width), height: wordHeight },
      };
    else place(from, last, line.width, before - line.width, wordHeight);
  }
  const { height, baseline } = line;
  const start = { span: spans.length, width: before, end: piece.start + last, height, baseline };
  line.width = before;
  const span = place(last, consumed, before, width - before, grow(last, consumed));
  rememberLineEndHang(line, span, piece, measurer, false, room, undefined, typography);
  line.width = width;
  line.end = piece.start + consumed;
  return { count, start };
}
