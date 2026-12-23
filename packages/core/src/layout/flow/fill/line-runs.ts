// What the page rules ask of the lines of one paragraph profile.

import { LINE_FLAGS, type LineProfile, type ParagraphProfile } from '../../boxes/block-box.ts';
import type { PendingLine } from '../../pending-line.ts';
import type { FlowPlace } from '../flow-token.ts';
import type { FlowRules } from './flow-rules.ts';
import { PageFaultError } from './page-fault.ts';

export const lineCount = (lines: LineProfile): number => lines.heights.length;

export const breaksAfter = (lines: LineProfile, line: number): boolean =>
  (lines.flags[line]! & (LINE_FLAGS.pageBreakAfter | LINE_FLAGS.columnBreakAfter)) !== 0;

/** The height that a line needs above the bottom of the text area when it is the last there. */
export const lineFit = (lines: LineProfile, line: number): number =>
  Math.max(0, lines.heights[line]! - (lines.hangs?.[line] ?? 0));

/** The height of lines `[from, to)`, as they stand. */
export function linesHeight(lines: LineProfile, from: number, to: number): number {
  let height = 0;
  for (let line = from; line < to; line += 1) height += lines.heights[line]!;
  return height;
}

/** The height that lines `[from, to)` need when the last of them is the last on the page. */
export function linesFit(lines: LineProfile, from: number, to: number): number {
  const height = linesHeight(lines, from, to);
  if (to <= from) return height;
  const last = to - 1;
  return height - Math.min(lines.heights[last]!, Math.max(0, lines.hangs?.[last] ?? 0));
}

/** The line after the first page or column break from `from` on, or the end of the paragraph. */
export function openingEnd(lines: LineProfile, from: number): number {
  for (let line = from; line < lineCount(lines); line += 1)
    if (breaksAfter(lines, line)) return line + 1;
  return lineCount(lines);
}

/** Whether no line in `[from, to)` holds more than a break. */
export function holdsOnlyBreaks(lines: LineProfile, from: number, to: number): boolean {
  for (let line = from; line < to; line += 1)
    if (!(lines.flags[line]! & LINE_FLAGS.onlyBreak)) return false;
  return true;
}

/** The place where a line starts. Below lines with the same offset it says how many there are. */
export function placeOf(
  { offsets }: LineProfile,
  block: string,
  line: number,
  /** Where the lines go on, when they are those of a later page alone. */
  first: Shown | null = null
): FlowPlace {
  const offset = offsets[line]!;
  let above = line;
  while (above > 0 && offsets[above - 1] === offset) above -= 1;
  const skipped = line - above + shownBefore(first, offset);
  return { block, offset, ...(skipped > 0 ? { skipped } : {}) };
}

/** An offset, and the lines at it that stand on earlier pages (`FlowPlace.skipped`). */
type Shown = Pick<FlowPlace, 'offset' | 'skipped'>;
const shownBefore = (first: Shown | null, offset: number): number =>
  first?.offset === offset ? (first.skipped ?? 0) : 0;

/**
 * The lines of a paragraph from `from` on, out of lines that were broken from its offset on. A
 * field's result has one offset, so its lines are broken again from the first one.
 */
export function withoutShown(
  broken: readonly PendingLine[],
  { offset, skipped = 0 }: Shown
): readonly PendingLine[] {
  let same = 0;
  while (same < skipped && same < broken.length - 1 && broken[same]!.start === offset) same += 1;
  return same > 0 ? broken.slice(same) : broken;
}

/** The place of `to` among lines that go on at `from`, or their end. */
export function endAmong(
  broken: readonly PendingLine[],
  from: Shown,
  to: FlowPlace | null
): number {
  if (!to) return broken.length;
  const first = broken.findIndex(({ start }) => start === to.offset);
  return first + (to.skipped ?? 0) - shownBefore(from, to.offset);
}

/** The line that a place names. `first` as in `placeOf`, for lines that start there. */
export function lineAt(lines: LineProfile, place: FlowPlace, first: Shown | null = null): number {
  let [low, high] = [0, lineCount(lines)];
  while (low < high) {
    const middle = (low + high) >> 1;
    if (lines.offsets[middle]! < place.offset) low = middle + 1;
    else high = middle;
  }
  if (lines.offsets[low] !== place.offset)
    throw new PageFaultError(
      'lost-line',
      `No line of ${place.block} starts at ${place.offset}`,
      lines.offsets[Math.max(0, low - 1)]
    );
  return low + (place.skipped ?? 0) - shownBefore(first, place.offset);
}

/**
 * The first line at or after an offset, and whether it starts there. Lines that a float narrowed
 * end elsewhere than those of the box, so a later page can start between two lines of the box.
 */
export function lineFrom(
  lines: LineProfile,
  { offset, skipped = 0 }: Shown
): { readonly line: number; readonly exact: boolean } {
  const last = lineCount(lines) - 1;
  let line = 0;
  while (line < last && lines.offsets[line]! < offset && lines.offsets[line + 1]! <= offset)
    line += 1;
  const exact = lines.offsets[line] === offset;
  return { line: exact ? Math.min(last, line + skipped) : line, exact };
}

/**
 * Whether the first line holds nothing but a break, with text or another break after it. The
 * break then starts the rest on the next page. The line stays where it is, even on a full page,
 * and the space before and the rules of the paragraph go with the rest.
 */
export function opensWithBreak(
  { lines, anchors }: ParagraphProfile,
  { markFollowsPageBreak }: FlowRules
): boolean {
  if (anchors.length > 0 || !(lines.flags[0]! & LINE_FLAGS.onlyBreak)) return false;
  if (lines.flags[0]! & LINE_FLAGS.columnBreakAfter) return true;
  const count = lineCount(lines);
  if (count === 1) return markFollowsPageBreak;
  if (count === 2 && markFollowsPageBreak && lines.offsets[1] === lines.offsets[2]) return true;
  for (let line = 1; line < count; line += 1)
    if (!(lines.flags[line]! & LINE_FLAGS.empty)) return true;
  return false;
}

/**
 * Whether two paragraphs that follow each other share one border box (`w:pBdr`, CT_PBdr,
 * ECMA-376 Part 1, 17.3.1.24). The text after a leading break opens a box of its own.
 */
export const sharesBorders = (
  above: ParagraphProfile | undefined,
  below: ParagraphProfile | undefined,
  rules: FlowRules
): boolean =>
  above !== undefined &&
  below !== undefined &&
  below.rules.groupKey !== '' &&
  above.rules.groupKey === below.rules.groupKey &&
  !opensWithBreak(below, rules);
