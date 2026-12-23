// The words of a line of plain text.
//
// Only a word that may cross a line's end, or one beside a tab, a float or East Asian text, needs
// the placement rules of `breakParagraph`. Every other word opens where the pen stands, so it is
// measured, checked against the room and recorded, with the same record as any other word. A word
// that crosses the end without its spaces opens the next line, where no rule of the paragraph can
// keep it. One that neither clearly fits nor clearly crosses goes back to the caller.

import type { FieldAwarePiece } from './field-pieces.ts';
import type { ParagraphFlowOptions } from './paragraph-flow-options.ts';
import { automaticTextSpan } from './cjk-automatic-spacing.ts';
import { fitTextGroupOf } from './fit-text-groups.ts';
import { isFormFieldPlaceholder } from './fixed-width-spaces.ts';
import { isLayoutOwnedPiece } from './layout-owned-piece.ts';
import { pairKern, wordInkWidth } from './line-end-whitespace.ts';
import { growLineMetrics, isPlainStyle, runLineBox, type PendingLine } from './pending-line.ts';
import { rememberLineEndHang } from './paragraph-hanging-punctuation.ts';
import type { CjkParagraphTypography } from './cjk-typography.ts';
import { isRunKerningEnabled } from './run-kerning.ts';
import { displayText, type ResolvedRunStyle } from './run-style.ts';
import type { StyleSpanRecord, TextMeasurer } from './semantic-records.ts';

/** Latin text whose only break opportunities are its spaces and dashes. */
const PLAIN_TEXT = /^[\u0020-\u007e\u00a1-\u00ac\u00ae-\u024f]+$/;
/** How far the word must stay from the line's end. A closer one is a decision about that end. */
const CLEAR_ROOM_PT = 0.01;

const SPACE = 0x20;

/** A character that opens a word after a space whatever stands before it. */
const opensWord = (unit: number): boolean =>
  (unit >= 0x61 && unit <= 0x7a) ||
  (unit >= 0x41 && unit <= 0x5a) ||
  (unit >= 0x30 && unit <= 0x39) ||
  (unit >= 0xc0 && unit <= 0x24f && unit !== 0xd7 && unit !== 0xf7);

/**
 * Where the part of a piece ends that a `PlainPiece` may place: behind its last word that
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

/**
 * Whether a word of a plain line that crosses its end opens the next one: no space shrinks, no
 * word is cut and no mark hangs to keep it.
 */
export function turnsPlainly(
  flow: Pick<ParagraphFlowOptions, 'spaceShrink' | 'hyphenation'> | undefined,
  typography: CjkParagraphTypography
): boolean {
  const { hangingPunctuation, overflowPunctuation } = typography;
  return !flow?.spaceShrink && !flow?.hyphenation && !(hangingPunctuation ?? overflowPunctuation);
}

/** Words that a line breaker asks about in one step: some lines of text. */
const WORDS_AHEAD = 64;

/** The widths of the words of a piece up to `end`, read some lines ahead of the line in work. */
class WordWidths {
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

export interface PlainWordStart {
  readonly span: number;
  readonly width: number;
  readonly end: number;
  readonly height: number;
  readonly baseline: number;
}

export interface PlainWords {
  /** How many boundaries they consumed. */
  readonly count: number;
  /** What the line held before the last of them. */
  readonly start: PlainWordStart;
  /** The word after them opens the next line. */
  readonly endLine: boolean;
}

/** What the plain words of a paragraph have in common. */
export interface PlainWordRules {
  readonly paragraphId: string;
  readonly measurer: TextMeasurer;
  readonly typography: CjkParagraphTypography;
  /** The words of a line can share a span: no space between them stretches. */
  readonly joins: boolean;
  /** No rule of the paragraph keeps a word on the line that crosses its end without its spaces. */
  readonly turns: boolean;
}

/** The words of `piece` between `boundaries`, or undefined when the piece has rules of its own. */
export function plainPieceOf(
  rules: PlainWordRules,
  piece: FieldAwarePiece,
  face: ResolvedRunStyle,
  boundaries: readonly number[]
): PlainPiece | undefined {
  const end = boundaries.length > 3 ? plainWordsEnd(piece) : 0;
  return end > 0 ? new PlainPiece(rules, piece, face, boundaries, end) : undefined;
}

export class PlainPiece {
  private readonly widths: WordWidths;
  private readonly kerns: boolean;
  private readonly joins: boolean;

  constructor(
    private readonly rules: PlainWordRules,
    private readonly piece: FieldAwarePiece,
    /** The style that the piece measures in. */
    private readonly face: ResolvedRunStyle,
    private readonly boundaries: readonly number[],
    /** The words up to here are plain. */
    readonly end: number
  ) {
    this.widths = new WordWidths(rules.measurer, face, piece.text, boundaries, end);
    this.kerns = isRunKerningEnabled(face);
    this.joins = rules.joins && !this.kerns && isPlainStyle(piece.style);
  }

  /**
   * Place the words from `boundaries[index]` on that clearly fit on the line, which starts at
   * `origin` and may be `room` wide.
   */
  place(line: PendingLine, origin: number, room: number, index: number): PlainWords | null {
    const { text, start } = this.piece;
    const consumed = this.boundaries[index - 1] ?? 0;
    // A word of the piece and its space stand before the first one, on this line or the last one.
    if (consumed < 2 || line.end !== start + consumed) return null;
    if (line.spans.length === 0 && (line.width !== 0 || line.drawings.length > 0)) return null;
    if (text.charCodeAt(consumed - 2) === SPACE) return null;
    return this.joins
      ? this.joined(line, origin, room, index)
      : this.apart(line, origin, room, index);
  }

  /** Whether the word that ends at `boundaries[index]` stands between two spaces. */
  private isPlain(index: number): boolean {
    const { boundaries, end } = this;
    const { text } = this.piece;
    const from = boundaries[index - 1]!;
    const to = boundaries[index]!;
    return (
      to <= end &&
      text.charCodeAt(from - 1) === SPACE &&
      text.charCodeAt(to - 1) === SPACE &&
      opensWord(text.charCodeAt(from))
    );
  }

  private readonly measure = (part: string): number =>
    this.rules.measurer.measure(displayText(part, this.face), this.face);

  /** Whether that word crosses the end of a line that is `width` wide before it. */
  private crosses(index: number, width: number, room: number): boolean {
    if (!this.rules.turns) return false;
    const word = this.piece.text.slice(this.boundaries[index - 1]!, this.boundaries[index]!);
    const ink = wordInkWidth(word, this.measure);
    return ink !== undefined && width + ink > room + CLEAR_ROOM_PT;
  }

  /** Room for the text from `from` to `to`; the answer is its height. */
  private grow(line: PendingLine, from: number, to: number): number {
    const { face, piece, rules } = this;
    const shown = displayText(piece.text.slice(from, to), face);
    const metrics = rules.measurer.lineMetrics(face, shown);
    growLineMetrics(line, runLineBox(metrics, face));
    return metrics.height;
  }

  private span(from: number, to: number, x: number, width: number, height: number) {
    const { piece, rules } = this;
    return automaticTextSpan(
      piece,
      { paragraphId: rules.paragraphId, start: piece.start + from, end: piece.start + to },
      piece.text.slice(from, to),
      piece.style,
      x,
      width,
      height,
      0,
      false
    );
  }

  /** The line stands `before` wide in front of its last span, and takes no mark out of it. */
  private close(line: PendingLine, before: number, room: number): void {
    const { measurer, typography } = this.rules;
    const last = line.spans[line.spans.length - 1]!;
    line.width = before;
    rememberLineEndHang(line, last, this.piece, measurer, false, room, undefined, typography);
  }

  /** Each word has its own span. */
  private apart(line: PendingLine, origin: number, room: number, index: number) {
    const { boundaries, piece, widths, face } = this;
    let start: PlainWordStart | null = null;
    let endLine = false;
    let at = index;
    for (; at < boundaries.length && this.isPlain(at); at += 1) {
      const from = boundaries[at - 1]!;
      const to = boundaries[at]!;
      const width = widths.at(at);
      if (line.width + width + CLEAR_ROOM_PT > room) {
        endLine = start !== null && this.crosses(at, line.width, room);
        break;
      }
      const { height, baseline, spans } = line;
      start = { span: spans.length, width: line.width, end: line.end, height, baseline };
      if (this.kerns && spans.length > 0) {
        const before = piece.text.slice(boundaries[at - 2] ?? 0, from);
        line.width += pairKern(before, piece.text.slice(from, to), face, this.measure, piece);
      }
      spans.push(this.span(from, to, origin + line.width, width, this.grow(line, from, to)));
      this.close(line, line.width, room);
      line.width += width;
      line.end = piece.start + to;
    }
    return start && { count: at - index, start, endLine };
  }

  /** All words but the last share one span, as a carried word takes its own. */
  private joined(line: PendingLine, origin: number, room: number, index: number) {
    const { boundaries, piece, widths } = this;
    const from = boundaries[index - 1]!;
    let before = line.width;
    let width = line.width;
    let endLine = false;
    let at = index;
    for (; at < boundaries.length && this.isPlain(at); at += 1) {
      const next = width + widths.at(at);
      if (next + CLEAR_ROOM_PT > room) {
        endLine = at > index && this.crosses(at, width, room);
        break;
      }
      before = width;
      width = next;
    }
    if (at === index) return null;
    const last = boundaries[at - 2] ?? 0;
    const to = boundaries[at - 1]!;
    // The last word can still move to the next line with the text behind it, unless the line ends.
    if (last > from && !endLine) this.join(line, from, last, origin, before - line.width);
    const { height, baseline, spans } = line;
    const start = { span: spans.length, width: before, end: piece.start + last, height, baseline };
    if (endLine) this.join(line, from, to, origin, before - line.width + (width - before));
    else
      spans.push(this.span(last, to, origin + before, width - before, this.grow(line, last, to)));
    this.close(line, before, room);
    line.width = width;
    line.end = piece.start + to;
    return { count: at - index, start, endLine };
  }

  /** Place the words from `from` to `to` in one span, `width` wide. */
  private join(line: PendingLine, from: number, to: number, origin: number, width: number): void {
    const { piece } = this;
    const { spans } = line;
    const height = this.grow(line, from, to);
    const word = spans[spans.length - 1];
    // The word before is one of these words where nothing marks it. It takes them in, as
    // `coalesceIdeographicSpans` would when the line closes.
    if (
      word &&
      isWordOf(piece, word) &&
      word.range.end === piece.start + from &&
      word.box.height === height &&
      Math.abs(word.box.x + word.box.width - origin - line.width) <= 0.01
    ) {
      const { box, range } = word;
      spans[spans.length - 1] = {
        ...word,
        range: { paragraphId: range.paragraphId, start: range.start, end: piece.start + to },
        text: piece.text.slice(range.start - piece.start, to),
        box: { x: box.x, y: box.y, width: box.width + width, height },
      };
    } else spans.push(this.span(from, to, origin + line.width, width, height));
  }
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
