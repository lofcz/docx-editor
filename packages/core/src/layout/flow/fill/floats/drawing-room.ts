// The drawings that stand on the page being filled, and the text beside them.
//
// A drawing goes on the page with the line that anchors it. Text after it then wraps around it.
// Where a drawing reaches back over text above its anchor, that text was broken without it: the
// page is filled once more with the drawing known from the start. When the text that it moves
// carries its anchor off the page, the anchor stays off, with its drawing. Each drawing does each
// of the two at most once, so the filling ends.
//
// Text frames are in `page-frames.ts`. They go on the page with their anchor and follow the same
// way from there on.
//
// How text wraps, where an anchor measures from and what overlapping drawings do are the rules of
// the modules imported here. This file only says which drawings a page knows.

import { paragraphAnchorPublishers, fragmentAnchorFrame } from '../../../anchor-frame-lines.ts';
import { collectAnchoredDrawings } from '../../../anchored-drawing-collect.ts';
import {
  holdsDrawingIn,
  openingAbove,
  type BodyAnchorFrameBase,
} from '../../../body-flow-helpers.ts';
import type { LineProfile } from '../../../boxes/block-box.ts';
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
import {
  shiftAnchoredDrawingRecords,
  type AnchoredDrawingRecord,
  type InlineDrawingLayoutContext,
} from '../../../drawing-layout.ts';
import { shiftAnchoredDrawingY } from '../../../drawing-overlap.ts';
import { anchoredDrawingAtomsInParagraph } from '../../../drawing-atom-walk.ts';
import { paragraphDocumentOrderOf } from '../../../paragraph-document-order.ts';
import { columnBoxAt } from '../../../section-columns.ts';
import { walkStoryParagraphs } from '../../../story-paragraph-walk.ts';
import { pageClipRegion } from '../../../drawing-page-clip.ts';
import { createLinePlacement } from '../../../drawing-placement-exclusion.ts';
import { exclusionColumnLayoutOf } from '../../../exclusion-collection-inputs.ts';
import { pendingLineFlowExtentAtPlacement } from '../../../paragraph-flow.ts';
import { breakPreparedParagraph } from '../../../paragraph-break-request.ts';
import { createParagraphDrawingWrap } from '../../../paragraph-drawing-wrap.ts';
import { createOwnAnchorPageFit, linesWithOwnAnchorNeeds } from '../../../paragraph-own-anchors.ts';
import { groupOpeningExtentPt } from '../../../paragraph-fragment-borders.ts';
import type { PendingLine } from '../../../pending-line.ts';
import { paragraphIsRtl } from '../../../rtl-paragraph.ts';
import type { BlockFragmentRecord, LineRecord } from '../../../semantic-records.ts';
import type { OoxmlElement } from '../../../../store/package/ooxml-tree.ts';
import { tableBandSpaceAfter } from '../../../table-band-space-after.ts';
import {
  topAndBottomSkipBeforeLine,
  travellingTopAndBottomSkip,
} from '../../../top-and-bottom-clearance.ts';
import type { CarriedFloat, FlowPlace } from '../../flow-token.ts';
import type { FlowBlock, PageContent, PlacedBox } from '../../page-filler.ts';
import type {
  BesidePlace,
  ColumnFill,
  ColumnRegion,
  FloatRoom,
  LeftPlace,
  BottomWithNotes,
  NoteRoom,
  ParagraphBeside,
} from '../page-parts.ts';
import type { PricedLines } from '../keep-chain.ts';
import { endAmong, lineFrom, withoutShown } from '../line-runs.ts';
import type { FloatLayout } from './float-layout.ts';
import { ownMarkReferences } from '../../../boxes/own-mark-references.ts';
import { raisedFloatAnchors } from '../../../balanced-float-anchors.ts';
import { keptTableSkip } from '../../../table-float-exclusion.ts';
import { PageFrames, type FramePictures } from './page-frames.ts';
import { withSharedFrames } from './shared-frames.ts';
import { PageTables, tableZoneName, type CellsOfTable } from './page-tables.ts';
import type { RowReference } from '../table-notes.ts';
import type { PositionedRun } from './table-positioned.ts';
import type { TableBeside } from './table-beside.ts';

/** Two edges that differ by less only touch. */
const TOUCH = 0.01;
/** A paragraph breaks at most this often around its own drawings. */
const MAX_BREAKS = 8;
/** The page being filled is the only one that a room knows. */
const PAGE = 0;

/** The first paragraph that keeps with the next one, and so on up to `anchor`, or `anchor`. */
function chainHead(layout: FloatLayout, anchor: string): string {
  let head = layout.positionOf(anchor);
  if (head < 0) return anchor;
  const section = layout.sectionAt(head);
  for (let at = head - 1; at >= 0 && layout.sectionAt(at) === section; at -= 1) {
    const block = layout.blockAt(at);
    if (block?.kind !== 'paragraph') break;
    if (block.frame) continue;
    if (!block.keeps.keepNext) break;
    head = at;
  }
  const first = layout.blockAt(head);
  return first?.kind === 'paragraph' ? first.paragraph.id : anchor;
}

/** What one filling of a page tells the next one about its drawings. */
interface Known {
  /** Drawings that reach above their anchor, where the filling before placed them. */
  readonly zones: Map<string, ExclusionZone>;
  /** Floats that left the page with their anchor. Each does so once at most. */
  readonly gone: Set<string>;
  /** Paragraphs whose float moved them off the page. */
  readonly barred: Set<string>;
  /** Paragraphs of frames that would leave their anchor no room. They stay in the text. */
  readonly refused: Set<string>;
  /** Where the anchors stood of positioned tables that moved text above them. */
  readonly tops: Map<string, number>;
  /** Positioned tables that moved text above them from the run, by the name of their zone. */
  readonly running: Map<string, string>;
  /** The place of paragraphs in cells among the blocks of the story, for the tables of the page. */
  readonly cells: Map<string, number>;
  /** Raised tables that keep a place, and where an anchor there would stand. */
  readonly kept?: ReadonlyMap<string, number>;
}

/** What one run of balanced columns finds out counts for that run alone. */
const alsoKnown = (page: Known, kept: Known['kept']): Known => ({
  ...page,
  ...{ zones: new Map(page.zones), gone: new Set(page.gone), barred: new Set(page.barred) },
  ...{ refused: new Set(page.refused), tops: new Map(page.tops), running: new Map(page.running) },
  kept,
});

const nothingKnown = (): Known => ({
  zones: new Map(),
  gone: new Set(),
  barred: new Set(),
  refused: new Set(),
  tops: new Map(),
  running: new Map(),
  cells: new Map(),
});

interface PlacedText {
  readonly entry: PreparedParagraph;
  readonly section: string;
  readonly index: number;
  readonly column: number;
  readonly top: number;
  readonly bottom: number;
  /** The space below its last line that a positioned table must not reach (`tableBandSpaceAfter`). */
  readonly spaceAfter: number;
  readonly part: PlacedBox;
  readonly region: ColumnRegion;
  /** Null where the lines of its box hold. */
  readonly open: OpenParagraph | null;
}

interface PlacedTable {
  readonly block: string;
  readonly x: number;
  readonly width: number;
  readonly top: number;
  readonly bottom: number;
}

interface RoomState {
  readonly pending: readonly AnchoredDrawingRecord[];
  readonly deferred: readonly AnchoredDrawingRecord[];
  readonly deferCounts: ReadonlyMap<string, number>;
  readonly texts: number;
  readonly tables: number;
  readonly frames: ReturnType<PageFrames['mark']>;
  readonly positioned: ReturnType<PageTables['mark']>;
}

/** The lines that a paragraph got for this page, with what its drawings are placed by. */
interface OpenParagraph extends ParagraphBeside {
  readonly block: string;
  readonly entry: PreparedParagraph;
  readonly index: number;
  readonly opens: boolean;
  /** Its first line before floats push that down, and the room above it. */
  readonly top: number;
  readonly opening: number;
  /** The skip of each line that was asked for. */
  readonly skips: ReadonlyMap<number, number>;
}

/** A square whose text takes its wider side. */
const isWide = (input: ExclusionZone['input']): boolean =>
  input.mode === 'square' && input.textSide === 'largest';

const anchoringTables = new WeakMap<OoxmlElement, boolean>();
/** Whether a cell anchors a drawing. */
function anchorsDrawings(table: OoxmlElement, drawings: InlineDrawingLayoutContext): boolean {
  let known = anchoringTables.get(table);
  if (known === undefined) {
    known = false;
    for (const paragraph of walkStoryParagraphs([table]))
      if ((known = anchoredDrawingAtomsInParagraph(paragraph, drawings).length > 0)) break;
    anchoringTables.set(table, known);
  }
  return known;
}

class DrawingRoom implements FloatRoom {
  private pending: AnchoredDrawingRecord[] = [];
  private deferred: AnchoredDrawingRecord[] = [];
  private deferCounts = new Map<string, number>();
  private texts: PlacedText[] = [];
  private readonly tables: PlacedTable[] = [];
  /** The table being placed: what stood on the page before it. */
  private openTable: { state: RoomState; before: ReadonlySet<string> } | null = null;
  private readonly records = new WeakMap<PlacedText, BlockFragmentRecord>();
  private open: OpenParagraph | null = null;
  private region: ColumnRegion | null = null;
  private seen: readonly ExclusionZone[] | null = null;
  private sheet: BodyAnchorFrameBase | null = null;
  private readonly wraps = new Map<string, ReturnType<typeof createParagraphDrawingWrap>>();
  /** The block and the section of each drawing that was placed or moved on. */
  private readonly homes = new Map<string, { anchor: { id: string }; section: string }>();
  private readonly frames: PageFrames;
  private readonly positioned: PageTables;
  /** Tables that share a text frame with paragraphs. */
  private readonly inFrames = new Set<string>();
  /** Where the drawings of a paragraph stood when it was broken last, and how often it was. */
  private readonly own = new Map<string, { zones: readonly ExclusionZone[]; rounds: number }>();
  /** How far the first line of a paragraph lands below its place (`landing`). */
  private readonly landings = new Map<string, number>();
  /** The lines of paragraphs ahead, where the keep rules asked for them last. */
  private readonly ahead = new Map<
    string,
    {
      readonly y: number;
      readonly width: number;
      readonly zones: readonly ExclusionZone[];
      readonly lines: PricedLines;
    }
  >();
  /** The region whose floats are being settled, over what is known for the page. */
  private settling: { readonly page: Known; readonly mark: RoomState; moves: boolean } | null =
    null;
  /** The page has to be filled again, because of a drawing. */
  asksAgain = false;
  /** The paragraphs of frames that left the text run. */
  private readonly taken = new Set<string>();

  constructor(
    private readonly layout: FloatLayout,
    private known: Known,
    carried: readonly CarriedFloat[],
    /** The height of the text area. */
    private readonly height: number,
    /** The floats of the page stand, but no text moves for them (`page-fault.ts`). */
    private readonly isStill = false
  ) {
    this.frames = new PageFrames(layout, height);
    this.positioned = new PageTables(layout, {
      zones: () => this.zones(),
      earlier: () => this.earlier(),
      anchorTop: (table) => this.known.tops.get(table),
      keptTop: (table) => this.known.kept?.get(table),
      cellsOf: (table, region) => this.cellsOf(table, region),
    });
    for (const float of carried)
      if (float.kind === 'drawing') this.arrive(float);
      else if (float.kind === 'frame') this.frameAt(layout.positionOf(float.id));
      else this.positioned.arrive(float);
  }

  get waits(): boolean {
    return this.frames.waits || this.positioned.waits;
  }

  get capsBottom(): number {
    return this.frames.capsBottom;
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
      paragraphOrder: this.order,
      paragraphIndex: (id) => (paragraphAt(layout.positionOf(id)) ? layout.positionOf(id) : -1),
      tableIndex: (id) =>
        layout.blockAt(layout.positionOf(id))?.kind === 'table' ? layout.positionOf(id) : -1,
      columns: layout.columnsOf(section),
    });
    this.wraps.set(section, wrap);
    return wrap;
  }

  private readonly order = {
    get: (id: string): number | undefined => {
      const own = this.layout.positionOf(id);
      return own >= 0 ? own : this.known.cells.get(id);
    },
  };

  cites(anchor: string, y: number, region: ColumnRegion): readonly RowReference[] {
    if (!this.positioned.waits) return [];
    const shared = this.positioned.anchorInRun(anchor);
    return [anchor, ...(shared === undefined ? [] : [shared])].flatMap((id) =>
      this.positioned.cites(id, y, region)
    );
  }

  leaveBehind(
    block: FlowBlock,
    place: LeftPlace,
    region: ColumnRegion
  ): 'nothing' | 'stays' | 'refill' {
    if (this.hasLeft(block.id)) return 'nothing';
    if (!this.positioned.stayBehind(block.id, place, region)) return 'nothing';
    const before = this.standing();
    this.positioned.publish(block.id, place.y, region);
    this.askFor(this.arrivals(before));
    return this.asksAgain ? 'refill' : 'stays';
  }

  /** Text had no room for a table of this anchor: with it, the anchor did not fit. */
  private hasLeft(anchor: string): boolean {
    const { gone } = this.known;
    return this.positioned.waitingAt(anchor).some((table) => gone.has(tableZoneName(table)));
  }

  get keptPlaces(): ReadonlyMap<string, number> | undefined {
    const { compatibilityMode } = this.layout.context.options;
    return hasCompatibilityRule(compatibilityMode, 'raisedFloatKeepsUnbalancedPlace')
      ? raisedFloatAnchors(this.positioned)
      : undefined;
  }

  settled<Text extends Pick<ColumnFill, 'why'>>(
    fill: () => Text,
    kept?: ReadonlyMap<string, number>
  ): Text {
    const page = this.known;
    const [mark, own] = [this.mark(), new Map(this.own)];
    const settling = (this.settling = { page, mark, moves: false });
    this.known = alsoKnown(page, kept);
    for (;;) {
      const text = fill();
      const stands = !this.asksAgain && !this.release(page.zones);
      // Notes, and a float that moves text above the region, ask for the whole page again.
      if (stands || settling.moves || (text.why === 'refill' && !this.asksAgain)) {
        this.known = page;
        this.settling = null;
        return text;
      }
      this.asksAgain = false;
      this.reset(mark);
      this.own.clear();
      for (const [block, broken] of own) this.own.set(block, broken);
    }
  }

  /** Forgets the floats that left with their anchor, but for `others`. Whether there were any. */
  release(others: ReadonlyMap<string, ExclusionZone> = new Map()): boolean {
    const { known, layout } = this;
    const gone = [...known.zones].filter(([id]) => !others.has(id) && !this.holds(id));
    for (const [id, zone] of gone) {
      known.zones.delete(id);
      known.gone.add(id);
      known.barred.add(known.running.get(id) ?? zone.anchorParagraphId);
      known.barred.add(chainHead(layout, zone.anchorParagraphId));
    }
    return gone.length > 0;
  }

  coversTop(block: FlowBlock, y: number, region: ColumnRegion): boolean {
    return this.positioned.coversTop(block.id, y, region);
  }

  bars(block: FlowBlock): boolean {
    return this.known.barred.has(block.id);
  }

  takes(
    block: FlowBlock,
    y: number,
    region: ColumnRegion,
    bottomWith: BottomWithNotes,
    before: () => FlowBlock | undefined
  ): 'aside' | 'cut' | null {
    if (block.box.profile.kind === 'table') {
      const table = this.positioned.take(
        block,
        y + this.anchorLanding(block.id, y, region),
        region,
        bottomWith
      );
      return table && (table === 'text' ? 'cut' : 'aside');
    }
    if (this.goesOnInText(block, before)) return null;
    return this.frameAt(this.layout.positionOf(block.id)) ? 'aside' : null;
  }

  /** The paragraph is of a frame that stays in the text, on this page or from the one before. */
  private goesOnInText(block: FlowBlock, before: () => FlowBlock | undefined): boolean {
    const { layout, known } = this;
    const frameOf = ({ id }: FlowBlock): string | undefined => {
      const entry = layout.blockAt(layout.positionOf(id));
      return entry?.kind === 'paragraph' ? entry.frame?.token : undefined;
    };
    const frame = frameOf(block);
    if (frame === undefined || known.refused.has(block.id)) return frame !== undefined;
    const above = before();
    if (!above || above.section !== block.section || frameOf(above) !== frame) return false;
    return known.refused.has(above.id) || !this.taken.has(above.id);
  }

  /** Holds the frame of a paragraph for its anchor. False for text that is in no frame. */
  private frameAt(index: number): boolean {
    const entry = this.layout.blockAt(index);
    if (entry?.kind !== 'paragraph' || !entry.frame) return false;
    this.taken.add(entry.paragraph.id);
    this.frames.take(entry, index, this.layout.spaceAt(index), entry.listItem);
    return true;
  }

  settle(anchor: string, y: number, region: ColumnRegion): 'stays' | 'refill' {
    if (!this.waits) return 'stays';
    const before = this.standing();
    const asides = this.asides();
    this.frames.publish({ id: anchor, y, lines: [], region }, this.framePictures(region));
    this.seen = null;
    if (!this.hasLeft(anchor)) this.positioned.publish(anchor, y, region);
    // A table that measures from the text and breaks stands where the others of its anchor do.
    const shared = this.positioned.anchorInRun(anchor);
    if (shared !== undefined && !this.hasLeft(shared)) this.positioned.publish(shared, y, region);
    this.shareFrames(asides);
    this.askFor(this.arrivals(before));
    return this.asksAgain ? 'refill' : 'stays';
  }

  /** How many paragraphs of frames and positioned tables stand on the page. */
  private asides(): { readonly frames: number; readonly tables: number } {
    return { frames: this.frames.fragments.length, tables: this.positioned.fragments.length };
  }

  /** The paragraphs and tables that came since then: those of one text frame share its room. */
  private shareFrames({ frames, tables }: ReturnType<DrawingRoom['asides']>): void {
    const paragraphs = this.frames.fragments.slice(frames);
    if (paragraphs.length === 0 || this.positioned.fragments.length === tables) return;
    const came = [...paragraphs, ...this.positioned.fragments.slice(tables)];
    const shared = withSharedFrames(came, this.layout, (paragraph, dy) =>
      shiftAnchoredDrawingRecords(this.pending, paragraph, dy)
    );
    if (!shared) return;
    this.frames.replaceFrom(frames, shared.asides);
    this.positioned.replaceFrom(tables, shared.asides);
    for (const table of shared.tables) this.inFrames.add(table);
    this.seen = null;
  }

  holds(drawing: string): boolean {
    return (
      this.frames.holds(drawing) ||
      this.positioned.standing.some(({ tableId }) => tableZoneName(tableId) === drawing) ||
      this.pending.some(({ drawingNodeId }) => drawingNodeId === drawing) ||
      this.deferred.some(({ drawingNodeId }) => drawingNodeId === drawing)
    );
  }

  /** All that text on the page wraps around now. */
  private zones(): readonly ExclusionZone[] {
    if (this.isStill) return [];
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
    const expected = [...this.known.zones].flatMap(([id, zone]) => (this.holds(id) ? [] : zone));
    const isPicture = ({ sourceKind }: ExclusionZone): boolean =>
      sourceKind !== 'frame' && sourceKind !== 'table';
    const pictures = [...placed, ...expected.filter(isPicture)];
    pictures.sort((left, right) => left.sourceOrder - right.sourceOrder);
    const asides = expected.filter((zone) => !isPicture(zone));
    const others = [...pictures, ...layout.standing, ...asides];
    return (this.seen = this.positioned.withZones(
      this.frames.withZones(others, pending, (section) =>
        exclusionColumnLayoutOf(layout.columnsOf(section), layout.contentWidth)
      )
    ));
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
    const prepared = layout.paragraphAt(index, region.width);
    // The text run holds a paragraph of a frame only where the frame was refused.
    const isRefused = prepared?.frame !== undefined;
    const entry = isRefused ? layout.unframedAt(index, region.width) : prepared;
    if (!entry) return null;
    const own = this.own.get(block.id)?.zones ?? [];
    const others = own.length > 0 ? [...own, ...this.zones()] : this.zones();
    const top = place.top - place.spaceBefore - place.ruleRoom;
    if (place.opens && this.positioned.waitingAt(block.id).length > 0)
      this.landings.set(block.id, this.landingAt(entry, index, place, region));
    const zones = place.opens
      ? this.positioned.zonesAt(
          block.id,
          top + this.landing(block.id),
          region,
          this.frames.zonesAt({ id: block.id, y: place.top, top, region }, others)
        )
      : others;
    const isClear = zones.length === 0 && profile.anchors.length === 0 && !isRefused && !this.waits;
    const hasLine = lineFrom(profile.lines, place).exact;
    if (isClear && hasLine && entry.available === input.widthPt) return null;
    return (this.open = this.opened(block, entry, index, place, region, zones));
  }

  /** Breaks a paragraph around `zones` and its own drawings, or without one of those. */
  private breaker(
    entry: PreparedParagraph,
    index: number,
    {
      opens,
      offset,
      skipped,
      top,
      spaceBefore,
    }: Pick<BesidePlace, 'opens' | 'offset' | 'skipped' | 'top' | 'spaceBefore'>,
    region: ColumnRegion,
    zones: readonly ExclusionZone[]
  ): (omitted?: string) => readonly PendingLine[] {
    const { layout, frame } = this;
    const wrap = this.wrapIn(region.section);
    const [left, right] = [region.x, region.x + region.width];
    const startOffset = opens ? 0 : offset;
    return (omitted) => {
      const reached = wrap.breakZones(
        entry,
        index,
        region.column,
        zones,
        frame,
        top,
        left,
        right,
        startOffset,
        spaceBefore,
        omitted
      );
      const request = paragraphLinesRequest(
        layout.context,
        entry,
        startOffset,
        {
          paragraphStartY: top,
          anchorParagraphStartY: top - wrap.displacement(PAGE, entry.paragraph.id),
          anchorFrameBase: frame(),
          regionBottomY: region.bottom,
          paragraphSpaceBefore: spaceBefore,
          pageExclusionZones: reached,
          suppressChrome: false,
        },
        layout.columnsOf(region.section).count > 1 ? region.width : undefined
      );
      const lines = breakPreparedParagraph({ ...request, cache: undefined, cacheKey: null });
      return withoutShown(lines, { offset, ...(skipped ? { skipped } : {}) });
    };
  }

  private profileOf(
    block: FlowBlock,
    entry: PreparedParagraph,
    lines: readonly PendingLine[]
  ): ReturnType<typeof paragraphProfile> {
    const { options, styleCascade, displayMode, authorFilter } = this.layout.context;
    const { profile } = block.box;
    return paragraphProfile(lines, {
      entry,
      styleCascade,
      listItem: entry.listItem,
      lineUnitPt: options.paragraphLineUnitPt,
      anchors: profile.kind === 'paragraph' ? profile.anchors : [],
      ownMarks: ownMarkReferences(entry.paragraph, displayMode, authorFilter).get(
        entry.paragraph.id
      ),
    });
  }

  /** `lines` with what the drawings that they anchor ask (`linesWithOwnAnchorNeeds`). */
  private withNeeds(
    entry: PreparedParagraph,
    index: number,
    broken: readonly PendingLine[],
    lines: LineProfile
  ): PricedLines {
    const { layout, frame } = this;
    const { options, displayMode, authorFilter, hostedStory, styleCascade } = layout.context;
    const raised = linesWithOwnAnchorNeeds(entry.paragraph, broken, {
      drawingLayout: options.inlineDrawingLayout,
      displayMode,
      revisionAuthorFilter: authorFilter,
      layoutTextboxStory: hostedStory?.layoutTextboxStoryFor,
      modern: () => frame().wrappedParagraphAnchorBottom === 'margin',
      opening: () =>
        openingAbove(entry, layout.blockAt(index - 1), styleCascade?.fixedParagraphSpacing),
      width: entry.available,
    });
    if (raised === broken) return lines;
    return {
      ...lines,
      heights: Float64Array.from(raised, ({ height }) => height),
      needs: Float64Array.from(raised, ({ height, need = height }) => need),
    };
  }

  linesAhead(block: FlowBlock, y: number, region: ColumnRegion): PricedLines | null {
    const { layout, ahead } = this;
    const { profile, input } = block.box;
    if (profile.kind !== 'paragraph') return null;
    const zones = this.zones();
    const known = ahead.get(block.id);
    if (known?.y === y && known.zones === zones && known.width === region.width) return known.lines;
    const index = layout.positionOf(block.id);
    const entry = layout.paragraphAt(index, region.width);
    if (!entry || entry.frame) return null;
    // The box has the lines of the first column. Another one can be narrower (`w:col`, 17.6.3).
    const isClear = zones.length === 0 && profile.anchors.length === 0;
    if (isClear && entry.available === input.widthPt) return null;
    const top = y + groupOpeningExtentPt(false, entry.borders);
    const place = { opens: true, offset: 0, top, spaceBefore: 0 };
    const broken = this.breaker(entry, index, place, region, zones)();
    const lines = this.withNeeds(entry, index, broken, this.profileOf(block, entry, broken).lines);
    ahead.set(block.id, { y, width: region.width, zones, lines });
    return lines;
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
    const { options, displayMode, authorFilter, hostedStory } = context;
    const { opens, spaceBefore, ruleRoom } = place;
    const story = hostedStory ? { layoutTextboxStory: hostedStory.layoutTextboxStoryFor } : {};
    const author = authorFilter ? { revisionAuthorFilter: authorFilter } : {};
    const [left, right] = [region.x, region.x + region.width];
    const { id } = entry.paragraph;

    const broken = this.breaker(entry, index, place, region, zones);
    const lines = broken();
    wrap.measure(PAGE, index, zones, lines, broken);

    const { lines: profileLines, notes } = this.profileOf(block, entry, lines);
    const skips = new Map<number, number>();
    let cursor = place.top;
    let first = place.top;
    const pageZones = (): readonly ExclusionZone[] =>
      wrap.select(entry, index, region.column, zones, { placement: true });
    const placement = createLinePlacement<PreparedParagraph>({
      cursorY: () => cursor,
      paragraphOrder: this.order,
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
      top: place.top,
      opening,
      skips,
      lines: profileLines,
      notes,
      broken: lines,
      priced: () => (opens ? this.withNeeds(entry, index, lines, profileLines) : profileLines),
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
        const extent = pendingLineFlowExtentAtPlacement(y, lines[0]!, above, tail);
        if (!opens) return extent;
        const tables = this.positioned.bandBeside(
          block.id,
          y + this.landing(block.id),
          extent,
          region
        );
        return Math.max(extent, this.frames.bandBeside(lines), tables);
      },
      tableSkip: (y) => {
        const above = placement.placementZonesForLine(entry, index, lines, 0, 0, y, new Map());
        return keptTableSkip(above, y, lines[0]?.exclusionSkipBefore);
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
        // Objects of the header are on every page, and the frames of the line go where it goes.
        const everywhere = zones.filter(
          (zone) =>
            layout.standing.includes(zone) ||
            (zone.sourceKind === 'frame' && zone.anchorParagraphId === id)
        );
        if (skip <= 0 || y + topAndBottomSkipBeforeLine(y, tall, everywhere, above) + tall > height)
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

  /** The `landing` of the anchor of a table whose turn comes at `y`, before the anchor's own. */
  private anchorLanding(table: string, y: number, region: ColumnRegion): number {
    const anchor = this.positioned.anchorInRun(table);
    if (anchor === undefined || this.zones().length === 0) return 0;
    const index = this.layout.positionOf(anchor);
    const entry = this.layout.paragraphAt(index, region.width);
    if (!entry || entry.frame) return 0;
    const place = { offset: 0, opens: true, top: y, spaceBefore: 0, ruleRoom: 0, joined: 0 };
    return this.landingAt(entry, index, place, region);
  }

  /** The `landing` of a paragraph that opens at `place`. */
  private landingAt(
    entry: PreparedParagraph,
    index: number,
    place: BesidePlace,
    region: ColumnRegion
  ): number {
    const { id } = entry.paragraph;
    // Its own floats move with the text, so they never move where it lands. The next table of a
    // paragraph measures from where the flow stands, whatever another table does to the text.
    const zones = this.zones().filter(
      ({ anchorParagraphId, sourceKind }) => anchorParagraphId !== id && sourceKind !== 'table'
    );
    const [line] = zones.length > 0 ? this.breaker(entry, index, place, region, zones)() : [];
    const band = line
      ? topAndBottomSkipBeforeLine(place.top, line.height, zones, place.spaceBefore)
      : 0;
    return Math.max(line?.exclusionSkipBefore ?? 0, band);
  }

  /**
   * How far the pictures of other paragraphs move the first line of one down. Its positioned tables
   * measure from there (`w:tblpY`), so text and table keep the distance that the author gave them.
   */
  private landing(paragraph: string): number {
    return this.landings.get(paragraph) ?? 0;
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
    const own = this.open?.block === block.id ? this.open : null;
    const entry = own?.entry ?? this.layout.paragraphAt(index, region.width);
    if (!entry) return 'stays';
    const before = this.standing();
    if (own) this.publish(own, part, bottom, region);
    const zones = this.arrivals(before);
    if (!this.asksAgain && zones.length > 0 && this.breaksAnew(block.id, zones)) {
      this.reset(state);
      return 'again';
    }
    this.askFor(zones);
    const { section, column } = region;
    const { compatibilityMode } = this.layout.context.options;
    const spaceAfter = part.to ? 0 : tableBandSpaceAfter(compatibilityMode, block.space.after);
    this.texts.push({
      ...{ entry, section, index, column, top: part.y, bottom, spaceAfter },
      ...{ part, region, open: own },
    });
    return this.asksAgain ? 'refill' : 'stays';
  }

  tableBeside(block: FlowBlock, region: ColumnRegion, wasBeside: boolean): TableBeside | null {
    this.openTable = null;
    const { layout } = this;
    const entry = layout.blockAt(layout.positionOf(block.id));
    const own = this.own.get(block.id)?.zones ?? [];
    const zones = [...own, ...this.zones()];
    const drawings = layout.context.options.inlineDrawingLayout;
    if (entry?.kind !== 'table') return null;
    const anchors = !!drawings && anchorsDrawings(entry.table, drawings);
    if (zones.length === 0 && !anchors && !wasBeside) return null;
    const state = this.mark();
    this.openTable = { state, before: this.standing() };
    return this.besideTable(entry.table, region, zones, () => this.reset(state));
  }

  /**
   * A positioned table that stands whole and anchors drawings in its cells, or null for another.
   * `settles` says whether its cells have made room for them; else the table is placed again.
   */
  private cellsOf(table: string, region: ColumnRegion): CellsOfTable | null {
    const { layout } = this;
    const entry = layout.blockAt(layout.positionOf(table));
    const drawings = layout.context.options.inlineDrawingLayout;
    if (entry?.kind !== 'table' || !drawings || !anchorsDrawings(entry.table, drawings))
      return null;
    const state = this.mark();
    const before = this.standing();
    // The paragraph that asks where its tables stand is still open.
    const forget = (): void => {
      const { open } = this;
      this.reset(state);
      this.open = open;
    };
    return {
      beside: this.besideTable(entry.table, region, this.own.get(table)?.zones ?? [], forget),
      settles: () => {
        const zones = this.arrivals(before);
        return zones.length === 0 || !this.breaksAnew(table, zones, true);
      },
      forget,
    };
  }

  /** What a table gets whose cells look at the page. */
  private besideTable(
    table: OoxmlElement,
    region: ColumnRegion,
    zones: readonly ExclusionZone[],
    begin: () => void
  ): TableBeside {
    const { layout, known, frame } = this;
    const { options, styleCascade, displayMode, authorFilter } = layout.context;
    const columns = layout.columnsOf(region.section);
    const index = layout.positionOf(table.id);
    const entry = layout.blockAt(index)!;
    const within = paragraphDocumentOrderOf(
      [entry],
      region.width,
      styleCascade,
      displayMode,
      authorFilter,
      options.compatibilityMode
    );
    for (const [id, place] of within)
      if (id !== table.id) known.cells.set(id, index + place / (within.size + 1));
    const collect = (records: readonly AnchoredDrawingRecord[]): void => {
      for (const { drawingNodeId: id } of records)
        this.homes.set(id, { anchor: table, section: region.section });
      this.collect(records);
    };
    return {
      begin,
      column: columns.count > 1 ? region.column : undefined,
      deps: {
        anchorFrameBase: frame,
        pageContentClip: () => pageClipRegion(frame()),
        publishAnchoredDrawings: collect,
        collectAnchoredDrawings: collect,
        columnBoxForParagraph: (box) =>
          columnBoxAt(columns, region.column, layout.contentWidth, box),
        onAnchorShift: (paragraph, dy) => {
          shiftAnchoredDrawingRecords(this.pending, paragraph, dy);
          this.seen = null;
        },
        onAnchorRepublish: (paragraph, records) => {
          this.pending = this.pending.filter(({ anchorParagraphId: id }) => id !== paragraph);
          this.pending.push(...records);
          this.seen = null;
        },
        pageExclusionZones: () => zones,
        paragraphOrderIndex: this.order.get,
        tableProbeFrame: () => `${region.section}:${region.column}:${region.bottom}`,
      },
    };
  }

  startOfTable(block: FlowBlock, y: number): number {
    return this.positioned.startOf(block.id, y);
  }

  textBeside(
    block: FlowBlock,
    rows: NonNullable<PlacedBox['rows']>,
    region: ColumnRegion
  ): PositionedRun['wrap'] {
    return this.positioned.textBeside(block.id, rows, region);
  }

  owe({ id }: FlowBlock, { row }: FlowPlace): void {
    if (row) this.positioned.owe(id, row);
  }

  get goingOn(): FloatRoom['goingOn'] {
    const { layout } = this;
    return this.positioned.goingOn.flatMap(({ id, row }) => {
      const position = layout.positionOf(id);
      const box = position < 0 ? undefined : layout.boxAt(position);
      if (!box || !row) return [];
      const block = {
        ...{ id, box, section: layout.sectionAt(position), space: { before: 0, after: 0 } },
        ...{ opensSection: false, closesSection: false },
      };
      return [{ block, from: { block: id, offset: 0, row } }];
    });
  }

  positionedRun(block: FlowBlock, y: number, region: ColumnRegion): PositionedRun | null {
    return this.positioned.inRun(block.id, y, region);
  }

  anchorTable(
    block: FlowBlock,
    top: number,
    bottom: number,
    region: ColumnRegion,
    rows: PlacedBox['rows'] | null
  ): 'stays' | 'again' | 'refill' {
    const { openTable } = this;
    this.openTable = null;
    if (openTable) {
      const zones = this.arrivals(openTable.before);
      if (zones.length > 0 && this.breaksAnew(block.id, zones, true)) {
        this.reset(openTable.state);
        return 'again';
      }
      this.askFor(zones);
    }
    this.region = region;
    if (rows?.floatingWrap) {
      const before = this.standing();
      this.positioned.ran(rows, region);
      this.seen = null;
      this.askFor(this.arrivals(before));
    } else if (rows?.positioned) this.positioned.ranWide(rows);
    if (!rows?.floatingWrap && bottom > top)
      this.tables.push({ block: block.id, x: region.x, width: region.width, top, bottom });
    return this.asksAgain ? 'refill' : 'stays';
  }

  /** The floats on the page, by the name of their zone. */
  private standing(): ReadonlySet<string> {
    return new Set([
      ...this.pending.map(({ drawingNodeId }) => drawingNodeId),
      ...this.frames.fragments.map(({ positionedFrame }) => `frame:${positionedFrame!.groupId}`),
      ...this.positioned.standing.map(({ tableId }) => tableZoneName(tableId)),
    ]);
  }

  /** Frames that leave their anchor no room stay in the text, so the page is filled again. */
  private keepInText(paragraphs: ReadonlySet<string>): void {
    const { refused } = this.known;
    if (this.isStill) return;
    for (const paragraph of paragraphs)
      if (!refused.has(paragraph)) {
        refused.add(paragraph);
        this.asksAgain = true;
      }
  }

  /** The text of the page ends here. A frame goes on with its anchor only where it has room. */
  end(): void {
    if (this.region && this.frames.waits) this.keepInText(this.frames.refusedAhead(this.region));
  }

  /** The zones of the floats that came since `before`. A refused frame asks for the page again. */
  private arrivals(before: ReadonlySet<string>): readonly ExclusionZone[] {
    const arrived = new Set([...this.standing()].filter((id) => !before.has(id)));
    if (arrived.size === 0) return [];
    this.seen = null;
    this.keepInText(this.frames.refused);
    return this.zones().filter(({ drawingNodeId: id }) => arrived.has(id));
  }

  /**
   * Asks for the page again when one of the floats moves text above its anchor. The tables of an
   * anchor stand in the order of the story, each where the text is after the one before it. So a
   * page is filled again for one table at a time.
   */
  private askFor(zones: readonly ExclusionZone[]): void {
    const { known } = this;
    if (this.asksAgain) return;
    for (const zone of zones) {
      const { drawingNodeId: id } = zone;
      if (known.zones.has(id) || known.gone.has(id) || !this.reachesBack(zone)) continue;
      const table = this.positioned.standing.find(({ tableId }) => tableZoneName(tableId) === id);
      const top = table && this.positioned.topOf(table.tableId);
      const isAbove = this.settling !== null && this.reachesBack(zone, this.settling.mark);
      if (isAbove) this.settling!.moves = true;
      for (const one of isAbove ? [known, this.settling!.page] : [known]) {
        one.zones.set(id, zone);
        if (table && top !== undefined) one.tops.set(table.tableId, top);
        else if (table) one.running.set(id, table.tableId);
      }
      this.asksAgain = true;
      if (table) return;
    }
  }

  /**
   * Whether the paragraph has to break around its own drawings where they stand now. A drawing
   * can move with the lines that it narrows, so a paragraph breaks a bounded number of times.
   */
  private breaksAnew(block: string, zones: readonly ExclusionZone[], inCells = false): boolean {
    const { zones: before = [], rounds = 0 } = this.own.get(block) ?? {};
    // Line placement clears the paragraph's own bands, but knows only those of drawings, and
    // none in a cell.
    // Lines beside a positioned table are broken with it from the start.
    const others = zones.filter(({ sourceKind }) => sourceKind !== 'table');
    const wrapping = others.filter(
      ({ input, sourceKind }) => inCells || input.mode !== 'topAndBottom' || sourceKind === 'frame'
    );
    const same =
      before.length === wrapping.length &&
      exclusionLayoutToken(before) === exclusionLayoutToken(wrapping);
    if (same || rounds >= MAX_BREAKS) return false;
    this.own.set(block, { zones: wrapping, rounds: rounds + 1 });
    return true;
  }

  /** Whether text above the anchor would have wrapped around the drawing, or a table cleared it. */
  private reachesBack(
    zone: ExclusionZone,
    { tables, texts }: Pick<RoomState, 'tables' | 'texts'> = { tables: Infinity, texts: Infinity }
  ): boolean {
    const { y: from, height: tall } = zone.verticalBand;
    if (
      this.tables
        .slice(0, tables)
        .some(({ top, bottom }) => from < bottom - TOUCH && from + tall > top + TOUCH)
    )
      return true;
    const coversSpace = zone.sourceKind === 'table' && zone.input.mode === 'topAndBottom';
    return this.texts
      .slice(0, texts)
      .some(({ entry, section, index, column, top, bottom, spaceAfter }) => {
        const end = bottom + (coversSpace ? spaceAfter : 0);
        return this.wrapIn(section)
          .select(entry, index, column, [zone])
          .some(({ verticalBand: { y, height } }) => y < end - TOUCH && y + height > top + TOUCH);
      });
  }

  /** Puts the floats on the page that a part anchors: waiting frames, and drawings of its lines. */
  private publish(
    { entry, broken, opens, skips, top, opening }: OpenParagraph,
    part: Pick<PlacedBox, 'y' | 'from' | 'to' | 'spaceBefore' | 'ruleRoom'>,
    bottom: number,
    region: ColumnRegion
  ): void {
    const { context } = this.layout;
    const columns = this.layout.columnsOf(region.section);
    const { options } = context;
    const { paragraph, indent, available } = entry;
    const { to } = part;
    const end = endAmong(broken, part.from, to);
    const range = {
      start: opens ? 0 : broken[0]!.start,
      end: to ? broken[end - 1]!.end : Infinity,
    };
    const holdsDrawings = holdsDrawingIn(paragraph, range);
    const anchorsFrames = opens && this.waits;
    if (end <= 0 || (!holdsDrawings && !anchorsFrames)) return;
    const pending = this.linesOf(entry, broken.slice(0, end), end === broken.length, {
      ...{ part, region, skips },
    });
    if (anchorsFrames) {
      const anchor = { id: paragraph.id, y: top, top: top - opening, lines: pending, region };
      const asides = this.asides();
      this.frames.publish(anchor, this.framePictures(region));
      this.seen = null;
      this.positioned.publish(paragraph.id, top - opening + this.landing(paragraph.id), region);
      this.shareFrames(asides);
      this.seen = null;
    }
    if (!holdsDrawings) return;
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
    const column = {
      x: region.x,
      y: paragraphBox.y,
      width: columns.widths[region.column] ?? region.width,
      height: paragraphBox.height,
    };
    const publish = this.picturesOf(paragraph, region);
    const place = (zones?: readonly ExclusionZone[]): void =>
      publish(paragraph, { box: paragraphBox, lines }, column, range, zones);
    if (!hasCompatibilityRule(compatibilityMode, 'columnOffsetsBesideSquare')) return place();
    const { open } = this;
    const before = this.mark();
    place(this.zones());
    if (anchoredDrawingAtomsInParagraph(paragraph, options.inlineDrawingLayout!).length < 2) return;
    // A square of the paragraph moves the column offsets of its other drawings.
    const zones = this.zones();
    if (!zones.some(({ anchorParagraphId: id, input }) => id === paragraph.id && isWide(input)))
      return;
    this.reset(before);
    this.open = open;
    place(zones);
  }

  /** Lines of a paragraph where they stand in its part of the page. */
  private linesOf(
    { paragraph, indent, available, props, alignment }: PreparedParagraph,
    lines: readonly PendingLine[],
    isEnd: boolean,
    {
      part,
      region,
      skips,
    }: {
      readonly part: Pick<PlacedBox, 'y' | 'spaceBefore' | 'ruleRoom'>;
      readonly region: ColumnRegion;
      readonly skips?: ReadonlyMap<number, number>;
    }
  ): readonly LineRecord[] {
    const { styleCascade, measurer } = this.layout.context;
    let y = part.y + part.spaceBefore + part.ruleRoom;
    return lines.map((pendingLine, line) => {
      if (line > 0) y += skips?.get(line) ?? 0;
      const { record } = placeBodyLine({
        pendingLine,
        paragraphId: paragraph.id,
        lineIndex: line,
        isLastLine: isEnd && line === lines.length - 1,
        y,
        columnX: region.x,
        indentLeft: indent.left,
        available,
        rtl: paragraphIsRtl(props),
        alignment,
        props,
        styleCascade,
        measurer,
        clipDrawing: (drawing) => drawing,
      });
      y += pendingLine.height;
      return record;
    });
  }

  /** The text and the tables of the run so far. Positioned tables read their boxes and lines. */
  private earlier(): readonly BlockFragmentRecord[] {
    const tables = this.tables.map(({ block, x, width, top, bottom }) => ({
      ...{ kind: 'table', tableId: block, rows: [] },
      box: { x, y: top, width, height: bottom - top },
    }));
    return [...this.texts.map((text) => this.recordOf(text)), ...tables] as BlockFragmentRecord[];
  }

  private recordOf(text: PlacedText): BlockFragmentRecord {
    let record = this.records.get(text);
    if (!record) {
      const { entry, part, region, open, top, bottom } = text;
      const broken =
        open?.broken ??
        withoutShown(
          breakPreparedParagraph({
            ...paragraphLinesRequest(this.layout.context, entry, part.from.offset),
            cache: undefined,
            cacheKey: null,
          }),
          part.from
        );
      const end = endAmong(broken, part.from, part.to);
      const skips = open ? { skips: open.skips } : {};
      const isEnd = end === broken.length;
      const lines = this.linesOf(entry, broken.slice(0, end), isEnd, { part, region, ...skips });
      const box = { x: region.x, y: top, width: region.width, height: bottom - top };
      const own = { kind: 'paragraph', paragraphId: entry.paragraph.id, lines, box };
      record = own as unknown as BlockFragmentRecord;
      this.records.set(text, record);
    }
    return record;
  }

  /** Places the drawings of a paragraph that stands in a column. */
  private picturesOf(paragraph: OoxmlElement, { section }: ColumnRegion) {
    const { options, displayMode, authorFilter, hostedStory, measurer } = this.layout.context;
    return paragraphAnchorPublishers(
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
          this.homes.set(id, { anchor: paragraph, section });
        this.collect(records);
      }
    ).publishPictures;
  }

  /** Drawings of a paragraph in a frame of a fixed height measure from the frame. */
  private framePictures(region: ColumnRegion): FramePictures {
    return (index, fragment, box) => {
      const entry = this.layout.blockAt(index);
      if (entry?.kind !== 'paragraph') return;
      this.picturesOf(entry.paragraph, region)(entry.paragraph, fragment, box);
    };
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

  /** A drawing that found no room on the page before stands at the top of this one. */
  private arrive({ id, moves, anchor, record }: CarriedFloat): void {
    const index = anchor ? this.layout.positionOf(anchor.id) : -1;
    if (index < 0 || !record) return;
    this.deferCounts.set(id, moves);
    this.homes.set(id, { anchor: anchor!, section: this.layout.sectionAt(index) });
    this.collect([shiftAnchoredDrawingY(record, -record.y)]);
  }

  mark(): RoomState {
    const { pending, deferred, deferCounts, texts } = this;
    return {
      pending: [...pending],
      deferred: [...deferred],
      deferCounts: new Map(deferCounts),
      texts: texts.length,
      tables: this.tables.length,
      frames: this.frames.mark(),
      positioned: this.positioned.mark(),
    };
  }

  reset(mark: unknown): void {
    const state = mark as RoomState;
    this.pending = [...state.pending];
    this.deferred = [...state.deferred];
    this.deferCounts = new Map(state.deferCounts);
    this.texts.length = state.texts;
    this.tables.length = state.tables;
    this.frames.reset(state.frames);
    this.positioned.reset(state.positioned);
    this.seen = null;
    this.open = null;
  }

  close(): { readonly placed: PageContent['floats']; readonly rest: readonly CarriedFloat[] } {
    const drawings = this.deferred.map((record) => {
      const { drawingNodeId: id } = record;
      return {
        id,
        record,
        kind: 'drawing' as const,
        moves: this.deferCounts.get(id) ?? 1,
        anchor: this.homes.get(id)!.anchor,
      };
    });
    return {
      placed: [
        ...this.pending.map((record) => {
          const { drawingNodeId: id, x, y } = record;
          return { id, x, y, record };
        }),
        ...this.frames.fragments.map((fragment) => {
          const { x, y } = fragment.box;
          return { id: fragment.paragraphId, x, y, fragment };
        }),
        ...this.positioned.fragments.map((fragment) => {
          const { x, y } = fragment.box;
          const inFrame = this.inFrames.has(fragment.tableId);
          return { id: fragment.tableId, x, y, fragment, ...(inFrame ? { inFrame } : {}) };
        }),
      ],
      rest: [...drawings, ...this.frames.rest, ...this.positioned.rest],
    };
  }
}

export interface PageWithFloats<Text> extends ReturnType<DrawingRoom['close']> {
  readonly text: Text;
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
  fill: (room: FloatRoom) => Text,
  /** No text moves for the drawings (`page-fault.ts`). */
  isStill = false
): PageWithFloats<Text> {
  const known = nothingKnown();
  const mark = notes?.mark();
  for (;;) {
    const room = new DrawingRoom(layout, known, carried, height, isStill);
    const text = fill(room);
    if (text.why !== 'refill') room.end();
    // Notes ask for the page again as well. That is not for this loop.
    const result = () => ({ text, ...room.close() });
    if (isStill) return result();
    if (text.why === 'refill' && !room.asksAgain) return result();
    if (!room.asksAgain && !room.release()) return result();
    notes?.reset(mark);
  }
}
