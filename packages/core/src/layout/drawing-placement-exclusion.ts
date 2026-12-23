import type { OoxmlElement } from '../store/package/ooxml-tree.ts';
import {
  anchoredDrawingAtomsInParagraph,
  drawingModelOffsetsInParagraph,
} from './drawing-atom-walk.ts';
import type { InlineDrawingLayoutContext } from './drawing-layout.ts';
import { synthesizeParagraphTopAndBottomZones, type ExclusionZone } from './drawing-exclusion.ts';
import { heightForWrap, lineHoldsContent, type PendingLine } from './pending-line.ts';
import { lineBandSkip } from './table-band-space-after.ts';

// By context first: whether an atom is anchored can depend on `projectionForAtom`.
const anyAnchorMemo = new WeakMap<InlineDrawingLayoutContext, WeakMap<OoxmlElement, boolean>>();

/** True when the paragraph anchors any drawing, whose own band then moves with the paragraph. */
export function anchorsAnyDrawing(
  paragraph: OoxmlElement,
  context: InlineDrawingLayoutContext | undefined
): boolean {
  if (!context) return false;
  let byParagraph = anyAnchorMemo.get(context);
  if (!byParagraph) {
    byParagraph = new WeakMap();
    anyAnchorMemo.set(context, byParagraph);
  }
  let value = byParagraph.get(paragraph);
  if (value === undefined) {
    value = anchoredDrawingAtomsInParagraph(paragraph, context).length > 0;
    byParagraph.set(paragraph, value);
  }
  return value;
}

/** Lines without text that precede a floating atom do not inherit its placement skip. */
function anchorLineSkipsExclusion(
  paragraph: OoxmlElement,
  context: InlineDrawingLayoutContext | undefined,
  line: PendingLine
): boolean {
  // A break's clearance belongs to the break, a band that reaches back past its anchor line
  // clears the line it crosses, and an anchor-only paragraph's mark keeps the clearance its
  // break gave it below the rectangles that leave it no passage.
  if (
    !context ||
    lineHoldsContent(line, false) ||
    line.breakClearance ||
    line.ownBandClearance ||
    line.anchorClearanceBefore !== undefined
  )
    return false;
  const offsets = drawingModelOffsetsInParagraph(paragraph);
  const atoms = anchoredDrawingAtomsInParagraph(paragraph, context);
  const starts = atoms
    .map((atom) => offsets.get(atom.atomId))
    .filter((offset): offset is number => offset !== undefined);
  if (starts.length === 0) return false;
  const first = starts.reduce((minimum, start) => Math.min(minimum, start), Infinity);
  if (line.end <= first) return true;
  return (
    starts.some((start) => start >= line.start && start < line.end) &&
    line.end <= first + 1 &&
    !atoms.some((atom) => {
      const start = offsets.get(atom.atomId);
      return (
        atom.projection.wrap === 'topAndBottom' &&
        start !== undefined &&
        start >= line.start &&
        start < line.end
      );
    })
  );
}

/** Combine page exclusions with anchors encountered earlier in this paragraph fragment. */
export function drawingZonesAtLinePlacement(
  options: Omit<
    Parameters<typeof synthesizeParagraphTopAndBottomZones>[0],
    'anchorLineTopByModelStart'
  > & {
    readonly pageZones: readonly ExclusionZone[];
    readonly brokenLines: readonly PendingLine[];
    readonly lineIndex: number;
    readonly fragmentFirstLine: number;
    readonly appliedSkipByLineIndex: ReadonlyMap<number, number>;
  }
): readonly ExclusionZone[] {
  const { pageZones, brokenLines, lineIndex, fragmentFirstLine, appliedSkipByLineIndex } = options;
  if (lineIndex <= fragmentFirstLine) return pageZones;
  const offsets = drawingModelOffsetsInParagraph(options.paragraph);
  if (offsets.size === 0) return pageZones;
  const anchorLineTopByModelStart = new Map<number, number>();
  let extent = 0;
  for (let index = fragmentFirstLine; index < lineIndex; index++) {
    const line = brokenLines[index]!;
    for (const modelStart of offsets.values()) {
      if (modelStart >= line.start && modelStart < line.end)
        anchorLineTopByModelStart.set(modelStart, extent);
    }
    extent += (appliedSkipByLineIndex.get(index) ?? line.exclusionSkipBefore ?? 0) + line.height;
  }
  if (anchorLineTopByModelStart.size === 0) return pageZones;
  return Object.freeze([
    ...pageZones,
    ...synthesizeParagraphTopAndBottomZones({ ...options, anchorLineTopByModelStart }),
  ]);
}

type PlacementOptions = Parameters<typeof drawingZonesAtLinePlacement>[0];

/** A paragraph entry as line placement reads it. */
interface PlacedParagraphEntry {
  readonly paragraph: OoxmlElement;
  readonly indent: { readonly left: number; readonly right: number };
  readonly available: number;
}

/**
 * {@link drawingZonesAtLinePlacement} bound to a body story: its page zones, the band its
 * anchors resolve across, the paragraph top after earlier bands displaced it, and the frame of
 * the sheet being filled, all read when a line is placed.
 */
export function createLinePlacement<Entry extends PlacedParagraphEntry>(story: {
  readonly cursorY: () => number;
  readonly paragraphOrder: Pick<ReadonlyMap<string, number>, 'get'>;
  readonly drawingLayout: InlineDrawingLayoutContext | undefined;
  readonly displayMode: PlacementOptions['displayMode'];
  readonly revisionAuthorFilter?: PlacementOptions['revisionAuthorFilter'];
  readonly pageZones: (entry: Entry, entryIndex: number) => readonly ExclusionZone[];
  readonly band: (entry: Entry) => { readonly left: number; readonly right: number };
  readonly paragraphTop: (paragraphId: string, startY: number) => number;
  readonly columnIndex: () => number;
  readonly frameBase: () => NonNullable<PlacementOptions['frameBase']>;
  readonly layoutTextboxStory?: PlacementOptions['layoutTextboxStory'];
}) {
  const placementZonesForLine = (
    entry: Entry,
    entryIndex: number,
    brokenLines: readonly PendingLine[],
    lineIndex: number,
    fragmentFirstLine: number,
    fragmentParagraphStartY: number,
    appliedSkipByLineIndex: ReadonlyMap<number, number>
  ): readonly ExclusionZone[] => {
    const pageZones = story.pageZones(entry, entryIndex);
    if (!story.drawingLayout || lineIndex <= fragmentFirstLine) return pageZones;
    if (drawingModelOffsetsInParagraph(entry.paragraph).size === 0) return pageZones;
    const band = story.band(entry);
    return drawingZonesAtLinePlacement({
      paragraph: entry.paragraph,
      paragraphId: entry.paragraph.id,
      drawingLayout: story.drawingLayout,
      contentLeft: band.left,
      contentRight: band.right,
      paragraphStartY: story.paragraphTop(entry.paragraph.id, fragmentParagraphStartY),
      columnIndex: story.columnIndex(),
      displayMode: story.displayMode,
      ...(story.revisionAuthorFilter ? { revisionAuthorFilter: story.revisionAuthorFilter } : {}),
      frameBase: story.frameBase(),
      ...(story.layoutTextboxStory ? { layoutTextboxStory: story.layoutTextboxStory } : {}),
      pageZones,
      brokenLines,
      lineIndex,
      fragmentFirstLine,
      appliedSkipByLineIndex,
    });
  };

  const placementSkipBefore = (
    entry: Entry,
    entryIndex: number,
    brokenLines: readonly PendingLine[],
    lineIndex: number,
    fragmentFirstLine: number,
    fragmentParagraphStartY: number,
    pendingLine: PendingLine,
    appliedSkipByLineIndex: ReadonlyMap<number, number>,
    spaceBefore: number,
    bandAfter: number,
    ownBefore: number
  ): number => {
    if (anchorLineSkipsExclusion(entry.paragraph, story.drawingLayout, pendingLine)) {
      if (brokenLines.length !== 1 || lineHoldsContent(pendingLine, false)) return 0;
      // ECMA-376 Part 1, wp:wrapNone (CT_WrapNone, §20.4.2.15) leaves the picture
      // at its anchor. A w:tblpPr table (CT_TblPPr, §17.4.57, ST_VAnchor,
      // §17.18.100) can share that anchor or cover it from a later paragraph
      // when fixed to the page or margin.
      // Move the mark with its w:spacing (CT_Spacing, §17.3.1.33) once.
      const order = story.paragraphOrder.get(entry.paragraph.id);
      if (order === undefined) return 0;
      const tables = story
        .pageZones(entry, entryIndex)
        .filter(
          (zone) =>
            zone.sourceKind === 'table' &&
            (zone.pageFramedBand
              ? zone.input.mode === 'topAndBottom' &&
                (story.paragraphOrder.get(zone.anchorParagraphId) ?? -1) > order
              : zone.anchorParagraphId === entry.paragraph.id && !zone.continuedTablePart)
        );
      // The line breaker also checks narrow passages beside a square table.
      const square = tables.some((zone) => zone.input.mode === 'square');
      return Math.max(
        square ? (pendingLine.exclusionSkipBefore ?? 0) : 0,
        lineBandSkip(
          story.cursorY() - spaceBefore,
          heightForWrap(pendingLine) + spaceBefore,
          tables,
          0,
          bandAfter
        )
      );
    }
    // Own bands frame from above the spacing before, as `paragraph-flow` synthesizes them.
    const zones = placementZonesForLine(
      entry,
      entryIndex,
      brokenLines,
      lineIndex,
      fragmentFirstLine,
      fragmentParagraphStartY - spaceBefore,
      appliedSkipByLineIndex
    );
    const above = lineIndex === fragmentFirstLine ? spaceBefore : 0;
    const live =
      zones.length > 0
        ? lineBandSkip(story.cursorY(), heightForWrap(pendingLine), zones, above, bandAfter, {
            id: entry.paragraph.id,
            spaceAbove: lineIndex === fragmentFirstLine ? ownBefore : 0,
          })
        : 0;
    const breakSkip = pendingLine.exclusionSkipBefore ?? 0;
    return Math.max(live, breakSkip);
  };

  return { placementZonesForLine, placementSkipBefore };
}
