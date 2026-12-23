// The record that paint and caret read, for the part of a paragraph that one page shows.
//
// The filler decided where the part starts and ends and what stands at its edges
// (`PlacedBox`). Nothing here decides again: this puts the lines at their places.

import type { InlineDrawingRecord } from '../drawing-layout.ts';
import { atKeptBreakY } from '../body-flow-helpers.ts';
import { insetLeftOf } from '../block-reservations.ts';
import { placeBodyLine } from '../body-line-placement.ts';
import { isContentControlPlaceholder } from '../content-control-placeholder.ts';
import { emptyParagraphStyleFields } from '../empty-paragraph-style.ts';
import {
  listMarkerAlignShift,
  listMarkerLineOffset,
  markerLineStart,
  publishListMarker,
} from '../list-marker.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import { mergeBoundariesOf, remapMergedLines } from '../merged-paragraph-ranges.ts';
import { groupOpeningEdge, paragraphFragmentBorders } from '../paragraph-fragment-borders.ts';
import { paragraphBoxOutdent } from '../paragraph-indent.ts';
import { holdsOnlyPageBreak, type PendingLine } from '../pending-line.ts';
import { resolvedParagraphMarkChangeSites } from '../revision-formatting-projection.ts';
import { markRevisionFields, visibleParagraphMarkRevisionsOf } from '../revision-projection.ts';
import { paragraphIsRtl } from '../rtl-paragraph.ts';
import type { LayoutBox, LineRecord, ParagraphFragmentRecord } from '../semantic-records.ts';
import { rememberSingleOwner } from '../story-fragments.ts';
import { paragraphMergeGroupOf } from '../story-roots.ts';
import { pageTopLine } from '../suppress-top-spacing.ts';
import type { PlacedBox } from '../flow/page-filler.ts';
import type { ParagraphLinesContext, PreparedParagraph } from './paragraph-lines.ts';

/** What a part of a paragraph has around it on its page. */
export interface FragmentPlace {
  /** 0 for the part that opens the paragraph. */
  readonly index: number;
  /** The neighbours share the border box or the fill. Paint only. */
  readonly continuesAbove: boolean;
  readonly continuesBelow: boolean;
  readonly fillContinuesAbove: boolean;
  readonly fillContinuesBelow: boolean;
  readonly columnLeft: number;
  readonly columnWidth: number;
  /** The end of the text area. A fill or a side rule stops here. */
  readonly bottom: number;
  /** Nothing stands above the part on its page. */
  readonly opensPage: boolean;
  /** Room of the host below the text (`block-reservations.ts`). */
  readonly roomBelow: number;
  /** The paragraph stands in a text frame. */
  readonly inFrame?: true;
  clipDrawing(drawing: InlineDrawingRecord): InlineDrawingRecord;
  pageClip(): LayoutBox;
}

export interface ParagraphPart {
  readonly entry: PreparedParagraph;
  /** All lines of the paragraph, and the part `[from, to)` of them. */
  readonly lines: readonly PendingLine[];
  readonly from: number;
  readonly to: number;
  readonly placed: Pick<
    PlacedBox,
    'y' | 'spaceBefore' | 'ruleRoom' | 'opensWith' | 'keptBelow' | 'outOfFlow'
  >;
  /** An empty section mark that takes no room. It has no rules and no fill. */
  readonly isFlat?: boolean;
  /** Empty height above each line, where no text fits beside a float. */
  readonly skips?: ArrayLike<number> | null;
  readonly spaceAfter: number;
  readonly listItem: ResolvedListItem | undefined;
}

/** Whether the lines are the break in front of the text. Its rules frame the text after it. */
const standsBeforeText = ({ from, to, lines, placed }: ParagraphPart): boolean =>
  from === 0 &&
  placed.opensWith === null &&
  (to < lines.length || placed.keptBelow !== undefined) &&
  lines
    .slice(0, to)
    .every(
      (line) =>
        holdsOnlyPageBreak(line) || (line.spans.length === 0 && line.drawings.length === 0)
    );

export function paragraphFragment(
  part: ParagraphPart,
  place: FragmentPlace,
  { options, measurer, styleCascade, displayMode, authorFilter }: ParagraphLinesContext
): ParagraphFragmentRecord {
  const { entry, lines, from, to, placed, listItem, isFlat = false } = part;
  const { paragraph, indent, alignment, borders, props, shading } = entry;
  const paragraphId = paragraph.id;
  const rtl = paragraphIsRtl(props);
  const isLast = to === lines.length;
  const showsMarkup = displayMode === 'all-markup';

  const linesTop = placed.y + placed.spaceBefore + placed.ruleRoom;
  const records: LineRecord[] = [];
  let y = linesTop;
  let markerShift = 0;
  for (let at = from; at < to; at += 1) {
    if (at > from) y += part.skips?.[at] ?? 0;
    const opensPage = place.opensPage && at === from && y === 0;
    const pendingLine = pageTopLine(lines[at]!, entry.lineSpacing, styleCascade, opensPage);
    const { record, alignOffset } = placeBodyLine({
      pendingLine,
      paragraphId,
      lineIndex: at,
      isLastLine: at === lines.length - 1,
      y,
      columnX: place.columnLeft,
      indentLeft: indent.left,
      available: entry.available,
      rtl,
      alignment,
      props,
      styleCascade,
      measurer,
      clipDrawing: place.clipDrawing,
    });
    if (at === from) {
      const measure = Math.max(1, entry.available - (pendingLine.firstLineOffset ?? 0));
      markerShift = listMarkerAlignShift(
        listMarkerLineOffset(alignOffset, measure),
        alignment,
        rtl
      );
    }
    records.push(record);
    y += pendingLine.height;
  }

  const after = isLast ? part.spaceAfter + place.roomBelow : 0;
  const { strokes, bottomBorder, fillBox, height } = paragraphFragmentBorders({
    borders,
    topEdge: from === 0 ? groupOpeningEdge(place.continuesAbove, borders) : borders.top,
    closingEdge: place.continuesBelow ? undefined : borders.bottom,
    continuesAbove: place.continuesAbove,
    continuesBelow: place.continuesBelow,
    fillContinuesAbove: place.fillContinuesAbove,
    fillContinuesBelow: place.fillContinuesBelow,
    ...(place.inFrame ? {} : { flowBottomLimit: place.bottom }),
    inFrame: place.inFrame === true,
    isLast,
    fragmentIndex: place.index,
    topExtent: placed.ruleRoom,
    appliedAfter: after,
    top: placed.y,
    linesTop,
    linesBottom: y,
    regionX: place.columnLeft,
    indentLeft: indent.left,
    available: entry.available,
    outdent: paragraphBoxOutdent(indent, rtl),
    // In a group the break stands inside the box of the paragraph above.
    drawn: place.continuesAbove || !standsBeforeText(part),
  });

  const { revisions, formatRevision } = visibleParagraphMarkRevisionsOf(
    paragraph,
    displayMode,
    authorFilter
  );
  const changeSites = isLast
    ? resolvedParagraphMarkChangeSites(paragraph, displayMode, authorFilter)
    : [];
  // A view can lay several paragraphs out as one. The records then name the paragraphs that the
  // document has, or an edit there would address a place that the store does not hold.
  const group = paragraphMergeGroupOf(paragraph);
  const merged = group
    ? remapMergedLines(records, mergeBoundariesOf(group, displayMode, authorFilter))
    : null;
  const markerStart = markerLineStart(lines);
  const holdsMarker =
    markerStart === undefined ? place.index === 0 : records[0]!.range.start === markerStart;
  const marker = holdsMarker
    ? publishListMarker(
        listItem,
        measurer,
        records[0],
        place.columnLeft +
          markerShift +
          insetLeftOf(options.blockReservations, paragraphId, place.columnWidth, rtl),
        rtl ? indent.left + entry.available + indent.right : undefined,
        options.inlineDrawingLayout?.pictureBulletResource,
        showsMarkup ? revisions : undefined
      )
    : undefined;
  const placeholder = isContentControlPlaceholder(paragraph);
  const kept =
    placed.keptBelow === undefined ? undefined : { y: placed.keptBelow, clip: place.pageClip() };
  const fragment: ParagraphFragmentRecord = {
    kind: 'paragraph',
    id: `${paragraphId}#f${place.index}`,
    paragraphId,
    fragmentIndex: place.index,
    range: merged
      ? merged[merged.length - 1]!.range
      : {
          paragraphId,
          start: lines[from]!.start,
          end: records[records.length - 1]!.range.end,
        },
    props,
    styleId: entry.styleId,
    outlineLevel: entry.outlineLevel,
    alignment,
    spacing: { before: placed.spaceBefore, after },
    indent,
    ...(bottomBorder && !isFlat ? { bottomBorder } : {}),
    ...(strokes.length > 0 && !isFlat ? { borders: strokes } : {}),
    ...(kept || placed.outOfFlow ? { outOfFlow: true as const } : {}),
    ...(shading === undefined || isFlat
      ? {}
      : { shading, shadingBox: atKeptBreakY(fillBox, kept) }),
    tabStops: entry.tabStops,
    ...(marker ? { marker } : {}),
    ...(isLast ? { paragraphEnd: true as const } : {}),
    ...(isLast && showsMarkup ? markRevisionFields(revisions, formatRevision) : {}),
    ...(changeSites.length > 0 ? { markChangeSites: changeSites } : {}),
    ...(placeholder ? { localPlaceholder: true as const } : {}),
    lines: placeholder ? [] : (merged ?? records),
    ...emptyParagraphStyleFields(
      records,
      entry.markRunProperties,
      styleCascade?.themeFonts,
      isLast
    ),
    box: {
      x: place.columnLeft + indent.left,
      y: placed.y,
      width: entry.available,
      height,
    },
  };
  if (!merged) rememberSingleOwner(fragment);
  return fragment;
}
