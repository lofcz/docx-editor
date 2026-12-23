// The record that paint and caret read, for the part of a paragraph that one page shows.
//
// The filler decided where the part starts and ends and what stands at its edges
// (`PlacedBox`). Nothing here decides again: this puts the lines at their places.

import type { InlineDrawingRecord } from '../drawing-layout.ts';
import { atKeptBreakY } from '../body-flow-helpers.ts';
import { insetLeftOf } from '../block-reservations.ts';
import { bodyLineId } from '../body-line-id.ts';
import { placeBodyLine, type PlacedBodyLine } from '../body-line-placement.ts';
import { isContentControlPlaceholder } from '../content-control-placeholder.ts';
import { emptyParagraphStyleFields } from '../empty-paragraph-style.ts';
import {
  listMarkerAlignShift,
  listMarkerLineOffset,
  markerLineStart,
  publishListMarker,
} from '../list-marker.ts';
import { withLateLines, type FragmentFrame, type LineSource } from '../late-lines.ts';
import { lineHangingPunctuationAdvance } from '../line-hanging-punctuation.ts';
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
      (line) => holdsOnlyPageBreak(line) || (line.spans.length === 0 && line.drawings.length === 0)
    );

const uncut = (drawing: InlineDrawingRecord): InlineDrawingRecord => drawing;

/** What the lines of the part hold beside text. */
function contentOf({ lines, from, to }: ParagraphPart) {
  let [pictures, objects, pageFields] = [false, false, false];
  for (let at = from; at < to; at += 1) {
    const { drawings, spans } = lines[at]!;
    pictures ||= drawings.length > 0;
    for (const { equation, unsupported, inlineWidget, fieldAtom } of spans) {
      objects ||= equation !== undefined || unsupported !== undefined || inlineWidget !== undefined;
      pageFields ||= fieldAtom?.pageField !== undefined || fieldAtom?.pageRef !== undefined;
    }
  }
  return { hasOnlyText: !pictures && !objects, pictures, pageFields };
}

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
  const content = contentOf(part);
  const { columnLeft, opensPage } = place;
  const { skips } = part;
  // The lines can be asked for long after the page: they hold on to nothing else of it. Only a
  // picture is cut to its page, and is placed with it.
  const clipDrawing = content.pictures ? place.clipDrawing : uncut;
  const standing = (at: number, y: number): PendingLine =>
    pageTopLine(lines[at]!, entry.lineSpacing, styleCascade, opensPage && at === from && y === 0);
  const placeLine = (at: number, y: number): PlacedBodyLine =>
    placeBodyLine({
      pendingLine: standing(at, y),
      paragraphId,
      lineIndex: at,
      isLastLine: at === lines.length - 1,
      y,
      columnX: columnLeft,
      indentLeft: indent.left,
      available: entry.available,
      rtl,
      alignment,
      props,
      styleCascade,
      measurer,
      clipDrawing,
    });
  const source: LineSource = {
    count: to - from,
    spans() {
      let count = 0;
      for (let at = from; at < to; at += 1) count += lines[at]!.spans.length;
      return count;
    },
    lastId: () => bodyLineId(paragraphId, lines[to - 1]!.start, to - 1),
    holdsPageField: content.pageFields,
    bottomFrom(top) {
      let y = top;
      for (let at = from; at < to; at += 1) {
        if (at > from) y += skips?.[at] ?? 0;
        y += standing(at, y).height;
      }
      return y;
    },
    at(top) {
      const records: LineRecord[] = [];
      let y = top;
      for (let at = from; at < to; at += 1) {
        if (at > from) y += skips?.[at] ?? 0;
        const { record } = placeLine(at, y);
        records.push(record);
        y += record.box.height;
      }
      return records;
    },
    reach() {
      if (alignment !== 'left' || rtl) return undefined;
      let left = Infinity;
      let right = -Infinity;
      for (let at = from; at < to; at += 1) {
        const line = lines[at]!;
        if (line.compressesSpaces || lineHangingPunctuationAdvance(line) > 0) return undefined;
        for (const { box, style } of line.spans) {
          if (style.shaping) return undefined;
          const x = box.x + columnLeft;
          left = Math.min(left, x);
          right = Math.max(right, x + box.width);
        }
      }
      return { left, right };
    },
  };
  const linesBottom = source.bottomFrom(linesTop);
  /** The marker of a list item stands with its first line. */
  const opening = listItem ? placeLine(from, linesTop) : undefined;
  const markerShift = opening
    ? listMarkerAlignShift(
        listMarkerLineOffset(
          opening.alignOffset,
          Math.max(1, entry.available - (lines[from]!.firstLineOffset ?? 0))
        ),
        alignment,
        rtl
      )
    : 0;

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
    linesBottom,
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
    ? remapMergedLines(source.at(linesTop), mergeBoundariesOf(group, displayMode, authorFilter))
    : null;
  const markerStart = markerLineStart(lines);
  const holdsMarker =
    markerStart === undefined ? place.index === 0 : lines[from]!.start === markerStart;
  const marker = holdsMarker
    ? publishListMarker(
        listItem,
        measurer,
        opening?.record,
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
  // Written field by field: a layout makes a frame for every part of every page.
  const frame: { -readonly [Field in keyof FragmentFrame]: FragmentFrame[Field] } = {
    kind: 'paragraph',
    id: `${paragraphId}#f${place.index}`,
    paragraphId,
    fragmentIndex: place.index,
    range: merged
      ? merged[merged.length - 1]!.range
      : {
          paragraphId,
          start: lines[from]!.start,
          end: lines[to - 1]!.end,
        },
    props,
    styleId: entry.styleId,
    outlineLevel: entry.outlineLevel,
    alignment,
    spacing: { before: placed.spaceBefore, after },
    indent,
    tabStops: entry.tabStops,
    box: {
      x: place.columnLeft + indent.left,
      y: placed.y,
      width: entry.available,
      height,
    },
  };
  if (!isFlat) {
    if (bottomBorder) frame.bottomBorder = bottomBorder;
    if (strokes.length > 0) frame.borders = strokes;
    if (shading !== undefined) {
      frame.shading = shading;
      frame.shadingBox = atKeptBreakY(fillBox, kept);
    }
  }
  if (kept || placed.outOfFlow) frame.outOfFlow = true;
  if (marker) frame.marker = marker;
  if (isLast) {
    frame.paragraphEnd = true;
    if (showsMarkup) Object.assign(frame, markRevisionFields(revisions, formatRevision));
  }
  if (changeSites.length > 0) frame.markChangeSites = changeSites;
  if (placeholder) frame.localPlaceholder = true;
  const mark = emptyParagraphStyleFields(
    lines.slice(from, to),
    entry.markRunProperties,
    styleCascade?.themeFonts,
    isLast
  );
  if (mark.emptyParagraphStyle) frame.emptyParagraphStyle = mark.emptyParagraphStyle;
  if (mark.paragraphMarkSizePt !== undefined) frame.paragraphMarkSizePt = mark.paragraphMarkSizePt;
  if (merged) return { ...frame, lines: placeholder ? [] : merged };
  const fragment = placeholder
    ? { ...frame, lines: [] }
    : content.hasOnlyText
      ? withLateLines(frame, source, linesTop)
      : { ...frame, lines: source.at(linesTop) };
  rememberSingleOwner(fragment);
  return fragment;
}
