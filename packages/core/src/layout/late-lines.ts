// The line records of a paragraph fragment, made when somebody reads them.
//
// A layout has the fragments of every page, and the reader sees two or three pages. Where a
// fragment stands and how high it is follows from the broken lines. Their records, with a copy of
// each span at its place, are only read where the text is painted, hit or selected. So
// `ParagraphFragmentRecord.lines` of such a fragment makes them at the first read and keeps them.
// A paragraph with a picture or an equation is no such fragment: its page asks how far they paint.
// Neither is one with a widget or unsupported content, nor several paragraphs that a view shows as
// one. So such a fragment holds the text of its paragraph and nothing else.

import type { LineRecord, ParagraphFragmentRecord } from './semantic-records.ts';

/** The lines of a fragment, for any top. */
export interface LineSource {
  readonly count: number;
  /** How many spans the lines have together. */
  spans(): number;
  /** The id of the last line. */
  lastId(): string;
  /** A line shows a page number or the page of a reference. */
  readonly holdsPageField: boolean;
  /** The bottom of the last line when the first one stands at `top`. */
  bottomFrom(top: number): number;
  at(top: number): readonly LineRecord[];
  /**
   * The left end of the first text and the right end of the last on any line. Undefined where
   * only the records tell it, because alignment moves the text.
   */
  reach(): { readonly left: number; readonly right: number } | undefined;
}

/** A fragment without its lines. */
export type FragmentFrame = Omit<ParagraphFragmentRecord, 'lines'>;

interface Late {
  readonly frame: FragmentFrame;
  readonly source: LineSource;
  readonly top: number;
  records?: readonly LineRecord[];
}

const sources = new WeakMap<object, Late>();

// One getter for all fragments, so that they keep one shape.
const lines: PropertyDescriptor & ThisType<ParagraphFragmentRecord> = {
  configurable: true,
  enumerable: true,
  get() {
    const late = sources.get(this)!;
    return (late.records ??= late.source.at(late.top));
  },
};

/** The fragment of `frame` whose lines `source` places from `top` on, at the first read. */
export function withLateLines(
  frame: FragmentFrame,
  source: LineSource,
  top: number
): ParagraphFragmentRecord {
  const fragment = Object.defineProperty({ ...frame }, 'lines', lines) as ParagraphFragmentRecord;
  sources.set(fragment, { frame, source, top });
  return fragment;
}

/** What {@link withLateLines} made a fragment from, or undefined where the lines are at hand. */
export function lateLinesOf(fragment: ParagraphFragmentRecord): Omit<Late, 'records'> | undefined {
  return sources.get(fragment);
}

/** How many lines a fragment shows. */
export function lineCountOf(fragment: ParagraphFragmentRecord): number {
  return sources.get(fragment)?.source.count ?? fragment.lines.length;
}
