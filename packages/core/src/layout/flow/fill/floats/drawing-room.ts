// The drawings that stand on the page being filled, and the text beside them.
//
// A drawing goes on the page with the line that anchors it. Text after it then wraps around it.
// Where a drawing reaches back over text above its anchor, that text was broken without it: the
// page is filled once more with the drawing known from the start. When the text that it moves
// carries its anchor off the page, the anchor stays off, with its drawing. Each drawing does each
// of the two at most once, so the filling ends.
//
// How text wraps, where an anchor measures from and what overlapping drawings do are the rules of
// the modules imported here. This file only says which drawings a page knows.

import { paragraphAnchorPublishers, fragmentAnchorFrame } from '../../../anchor-frame-lines.ts';
import { collectAnchoredDrawings } from '../../../anchored-drawing-collect.ts';
import { holdsDrawingIn } from '../../../body-flow-helpers.ts';
import type { BodyAnchorFrameBase } from '../../../body-flow-helpers.ts';
import { placeBodyLine } from '../../../body-line-placement.ts';
import { paragraphLinesRequest, type PreparedParagraph } from '../../../boxes/paragraph-lines.ts';
import { paragraphProfile } from '../../../boxes/paragraph-profile.ts';
import { hasCompatibilityRule } from '../../../compatibility/compatibility-rules.ts';
import { drawingSourceOrder } from '../../../anchored-drawing-collect.ts';
import {
  collectExclusionZonesFromDrawings,
  exclusionLayoutToken,
  type ExclusionZone,
} from '../../../drawing-exclusion.ts';
import type { AnchoredDrawingRecord } from '../../../drawing-layout.ts';
import { shiftAnchoredDrawingY } from '../../../drawing-overlap.ts';
import { pageClipRegion } from '../../../drawing-page-clip.ts';
import { createLinePlacement } from '../../../drawing-placement-exclusion.ts';
import { exclusionColumnLayoutOf } from '../../../exclusion-collection-inputs.ts';
import { pendingLineFlowExtentAtPlacement } from '../../../paragraph-flow.ts';
import { breakPreparedParagraph } from '../../../paragraph-break-request.ts';
import { createParagraphDrawingWrap } from '../../../paragraph-drawing-wrap.ts';
import { createOwnAnchorPageFit } from '../../../paragraph-own-anchors.ts';
import { paragraphIsRtl } from '../../../rtl-paragraph.ts';
import type { LineRecord } from '../../../semantic-records.ts';
import type { OoxmlElement } from '../../../../store/package/ooxml-tree.ts';
import { tableBandSpaceAfter } from '../../../table-band-space-after.ts';
import {
  topAndBottomSkipBeforeLine,
  travellingTopAndBottomSkip,
} from '../../../top-and-bottom-clearance.ts';
import type { CarriedFloat } from '../../flow-token.ts';
import type { FlowBlock, PlacedBox } from '../../page-filler.ts';
import type {
  BesidePlace,
  ColumnFill,
  ColumnRegion,
  FloatRoom,
  NoteRoom,
  ParagraphBeside,
} from '../page-parts.ts';
import { lineFrom } from '../line-runs.ts';
import type { FloatLayout } from './float-layout.ts';

/** Two edges that differ by less only touch. */
const TOUCH = 0.01;
/** A paragraph breaks at most this often around its own drawings. */
const MAX_BREAKS = 8;
/** The page being filled is the only one that a room knows. */
const PAGE = 0;

export interface PlacedDrawing {
  readonly id: string;
  readonly x: number;
  readonly y: number;
  readonly record: AnchoredDrawingRecord;
}

/** What one filling of a page tells the next one about its drawings. */
interface Known {
  /** Drawings that reach above their anchor, where the filling before placed them. */
  readonly zones: Map<string, ExclusionZone>;
  /** Paragraphs whose drawing moved them off the page. */
  readonly barred: Set<string>;
}

interface PlacedText {
  readonly entry: PreparedParagraph;
  readonly section: string;
  readonly index: number;
  readonly column: number;
  readonly top: number;
  readonly bottom: number;
}

interface RoomState {
  readonly pending: readonly AnchoredDrawingRecord[];
  readonly deferred: readonly AnchoredDrawingRecord[];
  readonly deferCounts: ReadonlyMap<string, number>;
  readonly texts: number;
}

/** The lines that a paragraph got for this page, with what its drawings are placed by. */
interface OpenParagraph extends ParagraphBeside {
  readonly block: string;
  readonly entry: PreparedParagraph;
  readonly index: number;
  readonly opens: boolean;
  /** The skip of each line that was asked for. */
  readonly skips: ReadonlyMap<number, number>;
}

class DrawingRoom implements FloatRoom {
  private pending: AnchoredDrawingRecord[] = [];
  private deferred: AnchoredDrawingRecord[] = [];
  private deferCounts = new Map<string, number>();
  private texts: PlacedText[] = [];
  private open: OpenParagraph | null = null;
  private region: ColumnRegion | null = null;
  private seen: readonly ExclusionZone[] | null = null;
  private sheet: BodyAnchorFrameBase | null = null;
  private readonly wraps = new Map<string, ReturnType<typeof createParagraphDrawingWrap>>();
  /** The paragraph and the section of each drawing that was placed or moved on. */
  private readonly homes = new Map<string, { anchor: OoxmlElement; section: string }>();
  /** Where the drawings of a paragraph stood when it was broken last, and how often it was. */
  private readonly own = new Map<string, { zones: readonly ExclusionZone[]; rounds: number }>();
  /** The page has to be filled again, because of a drawing. */
  asksAgain = false;

  constructor(
    private readonly layout: FloatLayout,
    private readonly known: Known,
    carried: readonly CarriedFloat[],
    /** The height of the text area. */
    private readonly height: number
  ) {
    for (const float of carried) if (float.kind === 'drawing') this.arrive(float);
  }

  /** The wrap rules for the columns of one section. */
  private wrapIn(section: string): ReturnType<typeof createParagraphDrawingWrap> {
    const known = this.wraps.get(section);
    if (known) return known;
    const { layout } = this;
    const { options, displayMode, authorFilter, hostedStory } = layout.context;
    const paragraphAt = (index: number) => {
      const entry = layout.blockAt(index);
      return entry?.kind === 'paragraph' ? entry : undefined;
    };
    const wrap = createParagraphDrawingWrap({
      drawingLayout: options.inlineDrawingLayout,
      compatibilityMode: options.compatibilityMode,
      displayMode,
      ...(authorFilter ? { revisionAuthorFilter: authorFilter } : {}),
      ...(hostedStory ? { layoutTextboxStory: hostedStory.layoutTextboxStoryFor } : {}),
      paragraphAt,
      paragraphOrder: layout.order,
      paragraphIndex: (id) => (paragraphAt(layout.positionOf(id)) ? layout.positionOf(id) : -1),
      tableIndex: (id) =>
        layout.blockAt(layout.positionOf(id))?.kind === 'table' ? layout.positionOf(id) : -1,
      columns: layout.columnsOf(section),
    });
    this.wraps.set(section, wrap);
    return wrap;
  }

  bars(block: FlowBlock): boolean {
    return this.known.barred.has(block.id);
  }

  takes(): boolean {
    return false;
  }

  holds(drawing: string): boolean {
    return (
      this.pending.some(({ drawingNodeId }) => drawingNodeId === drawing) ||
      this.deferred.some(({ drawingNodeId }) => drawingNodeId === drawing)
    );
  }

  /** All that text on the page wraps around now. */
  private zones(): readonly ExclusionZone[] {
    if (this.seen) return this.seen;
    const { layout, pending, homes } = this;
    const drawings = layout.context.options.inlineDrawingLayout;
    const sections = new Set(pending.map(({ drawingNodeId: id }) => homes.get(id)!.section));
    const placed = [...sections].flatMap((section) =>
      drawings
        ? collectExclusionZonesFromDrawings(
            pending.filter(({ drawingNodeId: id }) => homes.get(id)!.section === section),
            drawings,
            0,
            layout.contentWidth,
            this.sourceOrder,
            exclusionColumnLayoutOf(layout.columnsOf(section), layout.contentWidth)
          )
        : []
    );
    const expected = [...this.known.zones].filter(([id]) => !this.holds(id));
    const pictures = [...placed, ...expected.map(([, zone]) => zone)];
    pictures.sort((left, right) => left.sourceOrder - right.sourceOrder);
    return (this.seen = [...pictures, ...layout.standing]);
  }

  private readonly sourceOrder = (drawing: string): number | undefined => {
    const { inlineDrawingLayout, drawingSourceOrder: order } = this.layout.context.options;
    return drawingSourceOrder(inlineDrawingLayout, order)(drawing);
  };

  private readonly frame = (): BodyAnchorFrameBase =>
    (this.sheet ??= this.layout.frame(this.height));

  beside(block: FlowBlock, place: BesidePlace, region: ColumnRegion): ParagraphBeside | null {
    const { layout } = this;
    const { profile, input } = block.box;
    this.open = null;
    this.region = region;
    if (profile.kind !== 'paragraph') return null;
    const index = layout.positionOf(block.id);
    const entry = layout.paragraphAt(index, region.width);
    if (!entry) return null;
    const own = this.own.get(block.id)?.zones ?? [];
    const zones = own.length > 0 ? [...own, ...this.zones()] : this.zones();
    const isClear = zones.length === 0 && profile.anchors.length === 0;
    const hasLine = lineFrom(profile.lines, place.offset).exact;
    if (isClear && hasLine && entry.available === input.widthPt) return null;
    return (this.open = this.opened(block, entry, index, place, region, zones));
  }

  private opened(
    block: FlowBlock,
    entry: PreparedParagraph,
    index: number,
    place: BesidePlace,
    region: ColumnRegion,
    zones: readonly ExclusionZone[]
  ): OpenParagraph {
    const { layout, frame, height } = this;
    const { context } = layout;
    const columns = layout.columnsOf(region.section);
    const wrap = this.wrapIn(region.section);
    const { options, displayMode, authorFilter, hostedStory, styleCascade } = context;
    const { opens, spaceBefore, ruleRoom } = place;
    const startOffset = opens ? 0 : place.offset;
    const story = hostedStory ? { layoutTextboxStory: hostedStory.layoutTextboxStoryFor } : {};
    const author = authorFilter ? { revisionAuthorFilter: authorFilter } : {};
    const [left, right] = [region.x, region.x + region.width];
    const { id } = entry.paragraph;

    const broken = (omitted?: string) => {
      const reached = wrap.breakZones(
        entry,
        index,
        region.column,
        zones,
        frame,
        place.top,
        left,
        right,
        startOffset,
        spaceBefore,
        omitted
      );
      const request = paragraphLinesRequest(
        context,
        entry,
        startOffset,
        {
          paragraphStartY: place.top,
          anchorParagraphStartY: place.top - wrap.displacement(PAGE, id),
          anchorFrameBase: frame(),
          regionBottomY: region.bottom,
          paragraphSpaceBefore: spaceBefore,
          pageExclusionZones: reached,
          suppressChrome: false,
        },
        columns.count > 1 ? region.width : undefined
      );
      return breakPreparedParagraph({ ...request, cache: undefined, cacheKey: null });
    };
    const lines = broken();
    wrap.measure(PAGE, index, zones, lines, broken);

    const { profile } = block.box;
    const { lines: profileLines, notes } = paragraphProfile(lines, {
      entry,
      styleCascade,
      listItem: entry.listItem,
      lineUnitPt: options.paragraphLineUnitPt,
      anchors: profile.kind === 'paragraph' ? profile.anchors : [],
    });
    const skips = new Map<number, number>();
    let cursor = place.top;
    let first = place.top;
    const pageZones = (): readonly ExclusionZone[] =>
      wrap.select(entry, index, region.column, zones, { placement: true });
    const placement = createLinePlacement<PreparedParagraph>({
      cursorY: () => cursor,
      paragraphOrder: layout.order,
      drawingLayout: options.inlineDrawingLayout,
      displayMode,
      ...author,
      pageZones,
      band: () =>
        columns.count > 1
          ? { left, right }
          : { left: 0, right: entry.indent.left + entry.available + entry.indent.right },
      paragraphTop: (paragraph, y) => y - wrap.displacement(PAGE, paragraph),
      columnIndex: () => region.column,
      frameBase: frame,
      ...story,
    });
    const pageFit = createOwnAnchorPageFit(entry.paragraph, {
      drawingLayout: options.inlineDrawingLayout,
      displayMode,
      revisionAuthorFilter: authorFilter,
      layoutTextboxStory: hostedStory?.layoutTextboxStoryFor,
      frameBase: frame,
      column: () => ({ x: region.x, width: region.width }),
    });
    const isLast = (line: number): boolean => line === lines.length - 1;
    const opening = spaceBefore + ruleRoom;
    /** The paragraph top that its anchors measure from: without the bands that pushed it down. */
    const paragraphTop = (skip: number): number =>
      first - opening + skip - this.bandSkip(lines[0]!, skip) - wrap.displacement(PAGE, id);

    return {
      block: block.id,
      entry,
      index,
      opens,
      skips,
      lines: profileLines,
      notes,
      broken: lines,
      skipBefore: (line, y) => {
        cursor = y;
        if (line === 0) first = y;
        const skip = placement.placementSkipBefore(
          entry,
          index,
          lines,
          line,
          0,
          first,
          lines[line]!,
          skips,
          spaceBefore,
          isLast(line) ? tableBandSpaceAfter(options.compatibilityMode, block.space.after) : 0,
          opens ? place.joined : 0
        );
        skips.set(line, skip);
        return skip;
      },
      openingExtent: (y, tail) => {
        const above = placement.placementZonesForLine(entry, index, lines, 0, 0, y, new Map());
        return pendingLineFlowExtentAtPlacement(y, lines[0]!, above, tail);
      },
      fitSkip: (line, skip) => lines[line]!.anchorClearanceBefore ?? skip,
      leaves: (line, y, skip) => {
        const above = line === 0 ? opening : 0;
        const top = (): number => paragraphTop(line === 0 ? skip : (skips.get(0) ?? 0));
        return pageFit.crosses(lines[line]!, isLast(line), top, y + skip - above, above);
      },
      clearsElsewhere: (line, y, skip) => {
        const tall = lines[line]!.height;
        const above = spaceBefore;
        const standing = zones.filter((zone) => layout.standing.includes(zone));
        if (skip <= 0 || y + topAndBottomSkipBeforeLine(y, tall, standing, above) + tall > height)
          return false;
        const own = travellingTopAndBottomSkip(y, tall, above, {
          inherited: pageZones(),
          withOwn: placement.placementZonesForLine(
            entry,
            index,
            lines,
            line + 1,
            line,
            first - above,
            new Map()
          ),
        });
        return own + tall <= height;
      },
    };
  }

  /** The part of a first line's skip that wrapping bands caused, not the anchor's own clearance. */
  private bandSkip(line: { readonly anchorClearanceBefore?: number }, skip: number): number {
    return Math.max(0, skip - (line.anchorClearanceBefore ?? 0));
  }

  anchor(
    block: FlowBlock,
    part: PlacedBox,
    bottom: number,
    region: ColumnRegion
  ): 'stays' | 'again' | 'refill' {
    const state = this.mark();
    const index = this.layout.positionOf(block.id);
    const entry = this.layout.paragraphAt(index, region.width);
    if (!entry) return 'stays';
    const { open } = this;
    const before = new Set(this.pending.map(({ drawingNodeId }) => drawingNodeId));
    if (open?.block === block.id) this.publish(open, part, bottom, region);
    const arrived = new Set(
      this.pending.map(({ drawingNodeId }) => drawingNodeId).filter((id) => !before.has(id))
    );
    if (arrived.size > 0) {
      this.seen = null;
      const zones = this.zones().filter(({ drawingNodeId: id }) => arrived.has(id));
      if (this.breaksAnew(block.id, zones)) {
        this.reset(state);
        return 'again';
      }
      for (const zone of zones) {
        const { drawingNodeId: id } = zone;
        if (this.known.zones.has(id) || !this.reachesBack(zone)) continue;
        this.known.zones.set(id, zone);
        this.asksAgain = true;
      }
    }
    const { section, column } = region;
    this.texts.push({ entry, section, index, column, top: part.y, bottom });
    return this.asksAgain ? 'refill' : 'stays';
  }

  /**
   * Whether the paragraph has to break around its own drawings where they stand now. A drawing
   * can move with the lines that it narrows, so a paragraph breaks a bounded number of times.
   */
  private breaksAnew(block: string, zones: readonly ExclusionZone[]): boolean {
    const { zones: before = [], rounds = 0 } = this.own.get(block) ?? {};
    const wrapping = zones.filter(({ input }) => input.mode !== 'topAndBottom');
    const same =
      before.length === wrapping.length &&
      exclusionLayoutToken(before) === exclusionLayoutToken(wrapping);
    if (same || rounds >= MAX_BREAKS) return false;
    this.own.set(block, { zones: wrapping, rounds: rounds + 1 });
    return true;
  }

  /** Whether text above the anchor would have wrapped around the drawing. */
  private reachesBack(zone: ExclusionZone): boolean {
    return this.texts.some(({ entry, section, index, column, top, bottom }) =>
      this.wrapIn(section)
        .select(entry, index, column, [zone])
        .some(({ verticalBand: { y, height } }) => y < bottom - TOUCH && y + height > top + TOUCH)
    );
  }

  /** Puts the drawings on the page that the lines of a part anchor. */
  private publish(
    { entry, broken, opens, skips }: OpenParagraph,
    part: Pick<PlacedBox, 'y' | 'to' | 'spaceBefore' | 'ruleRoom'>,
    bottom: number,
    region: ColumnRegion
  ): void {
    const { context } = this.layout;
    const columns = this.layout.columnsOf(region.section);
    const { options, displayMode, authorFilter, hostedStory, measurer } = context;
    const { paragraph, indent, available, props, alignment } = entry;
    const { to } = part;
    const end = to ? broken.findIndex(({ start }) => start === to.offset) : broken.length;
    const range = {
      start: opens ? 0 : broken[0]!.start,
      end: to ? broken[end - 1]!.end : Infinity,
    };
    if (end <= 0 || !holdsDrawingIn(paragraph, range)) return;
    let y = part.y + part.spaceBefore + part.ruleRoom;
    const pending: LineRecord[] = [];
    for (let line = 0; line < end; line += 1) {
      if (line > 0) y += skips.get(line) ?? 0;
      const { record } = placeBodyLine({
        pendingLine: broken[line]!,
        paragraphId: paragraph.id,
        lineIndex: line,
        isLastLine: line === broken.length - 1,
        y,
        columnX: region.x,
        indentLeft: indent.left,
        available,
        rtl: paragraphIsRtl(props),
        alignment,
        props,
        styleCascade: context.styleCascade,
        measurer,
        clipDrawing: (drawing) => drawing,
      });
      pending.push(record);
      y += broken[line]!.height;
    }
    const { compatibilityMode } = options;
    const anchors = fragmentAnchorFrame({
      pending,
      top: part.y,
      height: bottom - part.y,
      column: { x: region.x, width: region.width },
      indentLeft: indent.left,
      available,
      displacement: this.wrapIn(region.section).displacement(PAGE, paragraph.id),
      bandSkip: this.bandSkip(broken[0]!, skips.get(0) ?? 0),
      lineBeforeBandPush: hasCompatibilityRule(compatibilityMode, 'lineAnchorsBeforeBandPush'),
    });
    const { paragraphBox, lines } = anchors;
    const { publishPictures } = paragraphAnchorPublishers(
      [],
      {
        drawingLayout: options.inlineDrawingLayout,
        displayMode,
        ...(authorFilter ? { revisionAuthorFilter: authorFilter } : {}),
        ...(hostedStory ? { layoutTextboxStory: hostedStory.layoutTextboxStoryFor } : {}),
      },
      this.frame,
      () => pageClipRegion(this.frame()),
      measurer,
      this.sourceOrder,
      (records) => {
        for (const { drawingNodeId: id } of records)
          this.homes.set(id, { anchor: paragraph, section: region.section });
        this.collect(records);
      }
    );
    const column = {
      x: region.x,
      y: paragraphBox.y,
      width: columns.widths[region.column] ?? region.width,
      height: paragraphBox.height,
    };
    const besideSquare = hasCompatibilityRule(compatibilityMode, 'columnOffsetsBesideSquare');
    const zones = besideSquare ? this.zones() : undefined;
    publishPictures(paragraph, { box: paragraphBox, lines }, column, range, zones);
  }

  private collect(records: readonly AnchoredDrawingRecord[]): void {
    const { pending, deferred, deferCounts } = this;
    collectAnchoredDrawings(
      records,
      { pending, deferred, deferCounts },
      this.sourceOrder,
      this.frame
    );
    this.seen = null;
  }

  /**
   * A drawing that found no room on the page before stands at the top of this one. Its anchor
   * gives its place across the page, as if its paragraph stood here.
   */
  private arrive({ id, moves, anchor }: CarriedFloat): void {
    const { layout } = this;
    const index = anchor ? layout.positionOf(anchor.id) : -1;
    if (index < 0) return;
    const section = layout.sectionAt(index);
    const { lefts, widths } = layout.columnsOf(section);
    const [x, width] = [lefts[0]!, widths[0]!];
    const entry = layout.paragraphAt(index, width);
    if (!entry) return;
    const { context } = layout;
    const request = paragraphLinesRequest(context, entry);
    const broken = breakPreparedParagraph({ ...request, cache: undefined, cacheKey: null });
    const alone = new DrawingRoom(layout, { zones: new Map(), barred: new Set() }, [], this.height);
    const paragraph = { entry, broken, opens: true, skips: new Map() } as unknown as OpenParagraph;
    const bottom = broken.reduce((sum, line) => sum + line.height, 0);
    const region = { section, column: 0, x, width, top: 0, bottom: this.height, edge: this.height };
    alone.publish(paragraph, { y: 0, to: null, spaceBefore: 0, ruleRoom: 0 }, bottom, {
      ...region,
      opensPage: true,
      arrivesMoved: false,
    });
    const record = [...alone.pending, ...alone.deferred].find((one) => one.drawingNodeId === id);
    if (!record) return;
    this.deferCounts.set(id, moves);
    this.homes.set(id, alone.homes.get(id)!);
    this.collect([shiftAnchoredDrawingY(record, -record.y)]);
  }

  mark(): RoomState {
    const { pending, deferred, deferCounts, texts } = this;
    return {
      pending: [...pending],
      deferred: [...deferred],
      deferCounts: new Map(deferCounts),
      texts: texts.length,
    };
  }

  reset(mark: unknown): void {
    const state = mark as RoomState;
    this.pending = [...state.pending];
    this.deferred = [...state.deferred];
    this.deferCounts = new Map(state.deferCounts);
    this.texts.length = state.texts;
    this.seen = null;
    this.open = null;
  }

  close(): { readonly placed: readonly PlacedDrawing[]; readonly rest: readonly CarriedFloat[] } {
    return {
      placed: this.pending.map((record) => ({
        id: record.drawingNodeId,
        x: record.x,
        y: record.y,
        record,
      })),
      rest: this.deferred.map(({ drawingNodeId: id }) => ({
        id,
        kind: 'drawing',
        moves: this.deferCounts.get(id) ?? 1,
        anchor: this.homes.get(id)!.anchor,
      })),
    };
  }
}

export interface PageWithFloats<Text> extends ReturnType<DrawingRoom['close']> {
  readonly text: Text;
  /** Paragraphs that a drawing of theirs moved to the next page, for tests and reports. */
  readonly barred: readonly string[];
}

/**
 * Fills a page beside its drawings. `fill` runs all text of the page; it runs again when a
 * drawing moved text above its anchor, and when such a drawing lost its anchor to the next page.
 */
export function fillBesideDrawings<Text extends { readonly why: ColumnFill['why'] }>(
  layout: FloatLayout,
  carried: readonly CarriedFloat[],
  height: number,
  notes: NoteRoom | null,
  fill: (room: FloatRoom) => Text
): PageWithFloats<Text> {
  const known: Known = { zones: new Map(), barred: new Set() };
  const mark = notes?.mark();
  for (;;) {
    const room = new DrawingRoom(layout, known, carried, height);
    const text = fill(room);
    // Notes ask for the page again as well. That is not for this loop.
    const result = () => ({ text, ...room.close(), barred: [...known.barred] });
    if (text.why === 'refill' && !room.asksAgain) return result();
    const gone = room.asksAgain ? [] : [...known.zones].filter(([id]) => !room.holds(id));
    for (const [id, zone] of gone) {
      known.zones.delete(id);
      known.barred.add(zone.anchorParagraphId);
    }
    if (!room.asksAgain && gone.length === 0) return result();
    notes?.reset(mark);
  }
}
