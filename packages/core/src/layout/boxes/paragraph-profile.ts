// What pagination asks of one paragraph, taken from its broken lines and its resolved format.

import {
  holdsOnlyColumnBreak,
  paragraphPaintsNothing,
  sectionMarkHoldsNothing,
} from '../body-flow-helpers.ts';
import { paragraphMarkHidden } from '../hidden-paragraph-mark.ts';
import { groupOpeningExtentPt, groupOpeningGapPt } from '../paragraph-fragment-borders.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import { paragraphBorderExtentPt, paragraphBreaksBefore } from '../paragraph-style.ts';
import { holdsOnlyPageBreak, type PendingLine } from '../pending-line.ts';
import { noteInstance } from '../note-projection.ts';
import { sectionClosing } from '../section-mark-break.ts';
import type { StyleCascadeTable } from '../style-cascade.ts';
import { pageTopLine } from '../suppress-top-spacing.ts';
import {
  LINE_FLAGS,
  type BlockRules,
  type LineProfile,
  type NoteReference,
  type ParagraphProfile,
} from './block-box.ts';
import { paragraphOwnSpacing } from './neighbour-spacing.ts';
import { withOwnMarks, type OwnMarkReference } from './own-mark-references.ts';
import type { PreparedParagraph } from './paragraph-lines.ts';

/** The profile's inputs apart from the lines. */
export interface ParagraphFormat {
  readonly entry: PreparedParagraph;
  readonly styleCascade: StyleCascadeTable | undefined;
  readonly listItem: ResolvedListItem | undefined;
  readonly lineUnitPt: number | undefined;
  /** The floating objects anchored here. */
  readonly anchors: readonly string[];
  /** The references with a mark that the author wrote. */
  readonly ownMarks: readonly OwnMarkReference[] | undefined;
}

function flagsOf(line: PendingLine): number {
  if (!line.pageBreakAfter && !line.columnBreakAfter)
    return line.drawings.length === 0 && line.spans.every(({ text }) => text === '')
      ? LINE_FLAGS.empty
      : 0;
  return (
    (line.pageBreakAfter ? LINE_FLAGS.pageBreakAfter : 0) |
    (line.columnBreakAfter ? LINE_FLAGS.columnBreakAfter : 0) |
    (holdsOnlyPageBreak(line) || holdsOnlyColumnBreak(line) ? LINE_FLAGS.onlyBreak : 0)
  );
}

/** The values of a column that is zero in almost every paragraph, or null when all are zero. */
function sparse(lines: readonly PendingLine[], of: (line: PendingLine) => number) {
  let values: Float64Array | null = null;
  for (let at = 0; at < lines.length; at += 1) {
    const value = of(lines[at]!);
    if (value !== 0) (values ??= new Float64Array(lines.length))[at] = value;
  }
  return values;
}

export function lineProfile(
  lines: readonly PendingLine[],
  { entry, styleCascade }: Pick<ParagraphFormat, 'entry' | 'styleCascade'>
): LineProfile {
  const count = lines.length;
  const offsets = new Int32Array(count + 1);
  const heights = new Float64Array(count);
  const flags = new Uint8Array(count);
  for (let at = 0; at < count; at += 1) {
    const line = lines[at]!;
    offsets[at] = line.start;
    heights[at] = line.height;
    flags[at] = flagsOf(line);
  }
  offsets[count] = lines[count - 1]?.end ?? 0;
  return {
    offsets,
    heights,
    // A line that holds only the section mark may cross the bottom margin with all of it.
    hangs: sparse(lines, (line) => (line.sectionMarkOnly ? line.height : line.trailingSpacing)),
    topTrims: styleCascade?.suppressTopSpacing
      ? sparse(
          lines,
          (line) => line.height - pageTopLine(line, entry.lineSpacing, styleCascade, true).height
        )
      : null,
    flags,
  };
}

/** The references of the text, in order, each with the line that holds it. */
function notesOf(lines: readonly PendingLine[]): readonly NoteReference[] {
  const notes: NoteReference[] = [];
  for (let line = 0; line < lines.length; line += 1)
    for (const { noteNav, range } of lines[line]!.spans)
      if (noteNav?.direction === 'to-note')
        notes.push({
          note: noteInstance(noteNav.scopeId, noteNav.reference),
          offset: range.start,
          line,
        });
  return notes;
}

function emptyMarkOf(
  lines: readonly PendingLine[],
  { entry, listItem, anchors }: ParagraphFormat
): BlockRules['emptyMark'] {
  const own = { ...entry, listItem };
  if (entry.frame || anchors.length > 0 || !sectionMarkHoldsNothing(own, lines, undefined))
    return null;
  return {
    paints: !paragraphPaintsNothing(own, lines, undefined),
    hidden: paragraphMarkHidden(entry.paragraph),
  };
}

function rulesOf(lines: readonly PendingLine[], format: ParagraphFormat): BlockRules {
  const { entry, listItem, lineUnitPt, styleCascade } = format;
  const { borders, keeps } = entry;
  return {
    ...paragraphOwnSpacing({ ...entry, listItem }, lineUnitPt, styleCascade),
    keepNext: keeps.keepNext,
    keepLines: keeps.keepLines,
    widowControl: keeps.widowControl,
    // `w:pageBreakBefore` (CT_OnOff, ECMA-376 Part 1, 17.3.1.23).
    breakBefore: paragraphBreaksBefore(entry.props),
    closesSection: sectionClosing(entry.paragraph),
    emptyMark: emptyMarkOf(lines, format),
    frame: entry.frame
      ? { token: entry.frame.token, isDropCap: entry.frame.dropCapLines !== undefined }
      : null,
    groupKey: entry.borderGroupKey,
    fillKey: entry.fillGroupKey,
    borders: {
      top: paragraphBorderExtentPt(borders.top),
      between: groupOpeningExtentPt(true, borders),
      betweenGap: groupOpeningGapPt(true, borders),
      bottom: paragraphBorderExtentPt(borders.bottom),
    },
  };
}

export const paragraphProfile = (
  lines: readonly PendingLine[],
  format: ParagraphFormat
): ParagraphProfile => ({
  kind: 'paragraph',
  lines: lineProfile(lines, format),
  rules: rulesOf(lines, format),
  notes: withOwnMarks(
    notesOf(lines),
    format.ownMarks,
    lines.map(({ start }) => start)
  ),
  anchors: format.anchors,
});
