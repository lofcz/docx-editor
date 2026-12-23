// The positioned tables of the page being filled (`w:tblpPr`, CT_TblPPr, ECMA-376 Part 1, 17.4.57).
//
// Such a table leaves the text run and waits for its anchor: the next block of the run, or the
// next paragraph when the table measures from the page or the margin. It stands whole on the page
// where the anchor starts, and text runs around it. A table whose anchor moves on is owed to the
// next page. A table that has to break over pages stays in the run (`table-rows.ts`).
//
// Where a table stands and which tables break are the rules of the modules imported here.

import { ownMarkReferences } from '../../../boxes/own-mark-references.ts';
import { tableContentOf, type TableContent } from '../../../boxes/table-boxes.ts';
import { wholeTable, type WholeTablePlace } from '../../../boxes/table-run.ts';
import { ownTableStaysForAnchor } from '../../../earlier-line-push.ts';
import {
  TABLE_WRAP_MIN_PASSAGE_PT,
  type ExclusionColumnLayout,
  type ExclusionZone,
} from '../../../drawing-exclusion.ts';
import { isOutOfFlowFragment } from '../../../fragment-flow.ts';
import type { BlockFragmentRecord, TableFragmentRecord } from '../../../semantic-records.ts';
import type { TableFlowDeps } from '../../../table-flow-deps.ts';
import {
  addFloatingTableExclusions,
  admitsAtAnchor,
  positionedTableStart,
  requiredAnchorBand,
} from '../../../table-float-exclusion.ts';
import { sharesAnchor, type PositionedTableAnchor } from '../../../table-float-position.ts';
import { stackedTop } from '../../../table-float-stack.ts';
import { ownTableKeepsTop } from '../../../table-band-space-after.ts';
import { positionedTableDeps, type PinnedBreakDeps } from '../../../table-pinned-break.ts';
import { bandRisesAboveText } from '../../../table-wrap-zone.ts';
import type { CarriedFloat, TableRowPlace } from '../../flow-token.ts';
import type { FlowBlock } from '../../page-filler.ts';
import type { BottomWithNotes, ColumnRegion, LeftPlace } from '../page-parts.ts';
import { citesNotes, noteReferencesBesideText, type RowReference } from '../table-notes.ts';
import type { FloatLayout } from './float-layout.ts';
import { contentBeside, type TableBeside } from './table-beside.ts';
import type { PositionedRun } from './table-positioned.ts';

/** What a positioned table reads of its page. */
export interface PageAroundTables {
  /** All that text wraps around now. */
  zones(): readonly ExclusionZone[];
  /** The text and the tables that stand in the run. */
  earlier(): readonly BlockFragmentRecord[];
  /**
   * Where the anchor of a table stood in the filling before, when the table moved text above it.
   * The table keeps that place, and its anchor moves down with the text.
   */
  anchorTop(table: string): number | undefined;
  /** The same for a table that keeps its place in columns that balance, wherever its anchor goes. */
  keptTop(table: string): number | undefined;
  /** What the cells of a table need that anchor drawings; null for other tables. */
  cellsOf(table: string, region: ColumnRegion): CellsOfTable | null;
}

/** The cells of a table that stands whole, and the drawings that they put on the page. */
export interface CellsOfTable {
  readonly beside: TableBeside;
  /** Whether the text in the cells has made room for the drawings; else it is placed again. */
  settles(): boolean;
  /** The table was only asked where it would stand. */
  forget(): void;
}

interface Waiting {
  readonly block: Pick<FlowBlock, 'id' | 'box'>;
  readonly own: PositionedTableAnchor;
}

interface TablesState {
  readonly waiting: readonly Waiting[];
  readonly placed: number;
  readonly inFlow: number;
  readonly wide: number;
  readonly owed: number;
}

/** Two edges that differ by less only touch. */
const TOUCH = 0.001;

export const tableZoneName = (table: string): string => `table:${table}`;

type PositionedDeps = TableFlowDeps & PinnedBreakDeps;

/** The page that the inputs of a section's tables look at now. One object keeps their measures. */
const looking = new WeakMap<TableFlowDeps, { deps: PositionedDeps; at: { page: PageTables } }>();

export class PageTables {
  private waiting: readonly Waiting[] = [];
  private readonly placed: TableFragmentRecord[] = [];
  /** The section of the anchor of each placed table, and where that anchor stood. */
  private readonly sections: string[] = [];
  private readonly tops = new Map<string, number>();
  /** Parts in the run that text wraps beside. */
  private readonly inFlow: { fragment: TableFragmentRecord; section: string }[] = [];
  /** The rows of broken tables that stand on this page, and those for the next one. */
  private readonly rows: CarriedFloat[] = [];
  private readonly owed: CarriedFloat[] = [];
  /** Parts in the run over the whole width. Only a table that stacks on one of them asks. */
  private readonly wide: TableFragmentRecord[] = [];

  constructor(
    private readonly layout: FloatLayout,
    private readonly page: PageAroundTables
  ) {}

  get waits(): boolean {
    return this.waiting.length > 0;
  }

  get fragments(): readonly TableFragmentRecord[] {
    return this.placed;
  }

  private get parts(): readonly TableFragmentRecord[] {
    return this.inFlow.map(({ fragment }) => fragment);
  }

  /** The tables that stand outside the run now, also those whose rows were placed with it. */
  get standing(): readonly TableFragmentRecord[] {
    return [...this.placed, ...this.parts.filter(isOutOfFlowFragment)];
  }

  /** Where the anchor of a placed table stood. */
  topOf(table: string): number | undefined {
    return this.tops.get(table);
  }

  /**
   * Takes a table out of the run, to stand at its anchor. 'text' when it measures from the text:
   * then it ends the space after the block above.
   */
  take(
    block: FlowBlock,
    y: number,
    region: ColumnRegion,
    bottomWith: BottomWithNotes
  ): 'text' | 'page' | null {
    const own = this.anchorOf(block.id);
    if (!own) return null;
    const { layout } = this;
    const columns = layout.columnsOf(region.section);
    const { anchors } = layout.positionedTables(layout.positionOf(block.id));
    // Objects of the header stand behind the table. They are no part of the text before it.
    const { standing } = layout;
    const flow = {
      allowBreak: columns.count === 1,
      zones: new Map([[0, this.page.zones().filter((zone) => !standing.includes(zone))]]),
      page: 0,
      width: Math.min(...columns.widths),
      ...layout.tableFrames(region, y),
      sharesAnchor: sharesAnchor(anchors, own.table.id),
    };
    const standsAbove = (bottom: number): boolean =>
      admitsAtAnchor(own.table, this.depsAt(own.sourceIndex), { ...flow, bottom });
    if (!standsAbove(bottomWith([]))) return null;
    const { waiting } = this;
    this.waiting = [...waiting, { block, own }];
    // A table that leaves its notes no room breaks over pages, as one that is too tall does.
    const cited = this.cites(own.anchorId, y, region);
    if (cited.length > 0 && !standsAbove(bottomWith(cited))) {
      this.waiting = waiting;
      return null;
    }
    return own.float.vertAnchor === 'text' ? 'text' : 'page';
  }

  /** A table that the page before owes to this one. */
  arrive(float: CarriedFloat): void {
    if (float.row) {
      this.rows.push(float);
      return;
    }
    const { id } = float;
    const own = this.anchorOf(id);
    const box = this.layout.boxAt(this.layout.positionOf(id));
    if (own && box) this.waiting = [...this.waiting, { block: { id, box }, own }];
  }

  private anchorOf(table: string): PositionedTableAnchor | undefined {
    const position = this.layout.positionOf(table);
    if (position < 0) return undefined;
    return this.layout
      .positionedTables(position)
      .anchors.find(({ sourceIndex }) => sourceIndex === position);
  }

  /** What a positioned table needs that stays in the run at `y`, or null for another block. */
  inRun(table: string, y: number, region: ColumnRegion): PositionedRun | null {
    const frames = this.layout.tableFrames(region, y);
    const own = this.anchorOf(table);
    if (!own) return this.standsInLine(table) ? { ...frames, rules: {}, wrap: null } : null;
    const { floatRefusesOverlap, pinnedBreakAllowed } = this.depsAt(own.sourceIndex);
    return {
      ...frames,
      rules: { floatRefusesOverlap, pinnedBreakAllowed },
      wrap: wrapOf(own, region),
      stackTop: own.float.vertAnchor === 'text' ? undefined : this.stackTopOf(own),
    };
  }

  /** A table in line with the text (`w:tblpYSpec="inline"`) still measures across from its frame. */
  private standsInLine(table: string): boolean {
    const profile = this.layout.boxAt(this.layout.positionOf(table))?.profile;
    return profile?.kind === 'table' && tableContentOf(profile).structure?.float !== undefined;
  }

  /** The anchor of a table in the run, which other tables can wait for. */
  anchorInRun(table: string): string | undefined {
    return this.anchorOf(table)?.anchorId;
  }

  /** Where the table ends that `own` stacks on, when it is on the page. */
  private stackTopOf(own: PositionedTableAnchor): number | undefined {
    const { anchors } = this.layout.positionedTables(own.sourceIndex);
    return stackedTop(anchors, own, [...this.parts, ...this.wide, ...this.placed]);
  }

  /** A part of a positioned table stands in the run, with no text beside it. */
  ranWide(fragment: TableFragmentRecord): void {
    this.wide.push(fragment);
  }

  /** A part of a positioned table stands in the run, and text wraps beside it. */
  ran(fragment: TableFragmentRecord, region: ColumnRegion): void {
    this.inFlow.push({ fragment, section: region.section });
  }

  /**
   * Where a table of the run starts: below the table that it stacks on, or below the floats that
   * measure from the page and cross it.
   */
  startOf(table: string, y: number): number {
    let start = y;
    const own = this.anchorOf(table);
    const isOwn = own !== undefined;
    if (own?.float.vertAnchor === 'text') {
      const top = this.stackTopOf(own);
      if (top !== undefined) return top - own.float.yPt;
    }
    for (const {
      drawingNodeId,
      sourceKind,
      pageFramedBand,
      anchorParagraphId,
      verticalBand,
    } of this.page.zones()) {
      // Its own zone can be here from the filling before.
      if (sourceKind !== 'table' || drawingNodeId === tableZoneName(table)) continue;
      if (pageFramedBand !== true && !(isOwn && anchorParagraphId === table)) continue;
      const bottom = verticalBand.y + verticalBand.height;
      if (verticalBand.y <= start + TOUCH && bottom > start) start = bottom;
    }
    return start;
  }

  /** What rows of a broken table say of the text beside them, where it does not wait for the last. */
  textBeside(
    table: string,
    { box: { x, width } }: TableFragmentRecord,
    region: ColumnRegion
  ): PositionedRun['wrap'] {
    const { context, columnsOf } = this.layout;
    if (!context.styleCascade?.textBesideBrokenFloatingTable) return null;
    const own = this.anchorOf(table);
    if (own?.float.vertAnchor !== 'text' || own.float.ySpec) return null;
    if (columnsOf(region.section).count > 1) return null;
    const { left = 0, right = 0 } = own.float.distances ?? {};
    const before = x - left - region.x;
    const after = region.x + region.width - (x + width + right);
    return Math.max(before, after) > TABLE_WRAP_MIN_PASSAGE_PT + TOUCH ? wrapOf(own, region) : null;
  }

  owe(id: string, row: TableRowPlace): void {
    const own = this.anchorOf(id);
    if (own) this.owed.push({ id, kind: 'table', moves: 0, anchor: own.table, row });
  }

  /** The broken tables whose rows go on at the top of this page. */
  get goingOn(): readonly CarriedFloat[] {
    return this.rows;
  }

  /** The inputs of the tables of a section, looking at this page. */
  private depsAt(position: number): PositionedDeps {
    const { layout } = this;
    const own = layout.tableDeps(position);
    let known = looking.get(own);
    if (!known) {
      const at: { page: PageTables } = { page: this };
      const { anchors, breaks } = layout.positionedTables(position);
      const deps = {
        ...own,
        ...positionedTableDeps(anchors, breaks),
        pageExclusionZones: () => at.page.page.zones(),
        paragraphOrderIndex: (id: string) => {
          const place = at.page.layout.positionOf(id);
          return place < 0 ? undefined : place;
        },
      };
      known = { deps, at };
      looking.set(own, known);
    }
    known.at.page = this;
    return known.deps;
  }

  /** The tables that wait for an anchor, by name. */
  waitingAt(anchor: string): readonly string[] {
    return anchor === '' ? [] : this.waitingFor(anchor).map(({ own }) => own.table.id);
  }

  private waitingFor(anchor: string): readonly Waiting[] {
    return this.waiting.filter(({ own }) => anchor === '' || own.anchorId === anchor);
  }

  /** How far a table that rises above its anchor moved the text above. */
  private pushOf({ own }: Waiting, y: number): number {
    const top = this.page.anchorTop(own.table.id);
    return top === undefined || !bandRisesAboveText(own.float) ? 0 : Math.max(0, y - top);
  }

  /** The height that the tables of an anchor need from `y` on, where its first line would stand. */
  bandBeside(anchor: string, y: number, extent: number, region: ColumnRegion): number {
    const here = this.waitingFor(anchor);
    if (anchor === '' || here.length === 0) return 0;
    const { layout, page } = this;
    const position = here[0]!.own.sourceIndex;
    const byId = new Map(here.map((item) => [item.own.table.id, item]));
    return requiredAnchorBand(
      layout.positionedTables(position).anchors,
      new Set(byId.keys()),
      anchor,
      region.width,
      this.depsAt(position),
      {
        anchorY: y,
        anchorExtent: extent,
        ...layout.tableFrames(region, y),
        earlier: [...page.earlier(), ...this.parts, ...this.placed],
        pushOf: (table) => this.pushOf(byId.get(table)!, y),
      }
    );
  }

  /** Whether an anchor at the page top keeps its space there (`ownTableKeepsTop`). */
  coversTop(anchor: string, y: number, region: ColumnRegion): boolean {
    const { compatibilityMode } = this.layout.context.options;
    if (this.waitingFor(anchor).length === 0) return false;
    return ownTableKeepsTop(compatibilityMode, this.zonesAt(anchor, y, region, []), anchor);
  }

  /** Whether the tables of an anchor stay on the page when the anchor moves on. */
  stayBehind(anchor: string, { y, lead, extent, bottom, parted }: LeftPlace, region: ColumnRegion) {
    const here = this.waitingFor(anchor);
    if (anchor === '' || here.length === 0) return false;
    const { layout } = this;
    const { anchors } = layout.positionedTables(here[0]!.own.sourceIndex);
    // The next page would hold no more than this one: the tables are all that is on it.
    if (region.opensPage && this.page.earlier().length === 0 && this.standing.length === 0)
      return true;
    if (parted) {
      const isText = here.every(({ own }) => own.float.vertAnchor === 'text');
      if (isText && y + this.bandBeside(anchor, y, 0, region) <= bottom) return true;
    }
    // Without the room that its tables take, the anchor would stand here.
    if (y + lead + this.bandBeside(anchor, y + lead, extent - lead, region) > bottom) return false;
    return ownTableStaysForAnchor(this.zonesAt(anchor, y, region, []), anchor, {
      column: layout.columnsOf(region.section).count > 1 ? region.column : undefined,
      keepWhole: layout.context.styleCascade?.doNotBreakWrappedTables === true,
      pushed: Math.max(0, ...here.map((item) => this.pushOf(item, y))),
      positionedTables: anchors,
      cursorY: y,
      extent,
      bottom,
    });
  }

  /**
   * The tables of an anchor where they stand when it starts at `y`, in the order of the story.
   * The drawings in their cells go on the page with 'publish'.
   */
  private standAt(
    anchor: string,
    y: number,
    region: ColumnRegion,
    purpose: 'ask' | 'publish' = 'ask'
  ): readonly TableFragmentRecord[] {
    const { layout, page } = this;
    const stand: TableFragmentRecord[] = [];
    for (const item of this.waitingFor(anchor)) {
      const { own, block } = item;
      const { profile } = block.box;
      if (profile.kind !== 'table') continue;
      const { anchors } = layout.positionedTables(own.sourceIndex);
      const earlier = page.earlier();
      const others = [...earlier, ...this.parts, ...this.placed, ...stand];
      const top = page.keptTop(own.table.id) ?? y - this.pushOf(item, y);
      const { frames } = layout.tableFrames(region, y);
      const deps = this.depsAt(own.sourceIndex);
      const start = positionedTableStart(
        own.table,
        top,
        region.width,
        frames,
        others,
        earlier.length,
        deps,
        region.bottom
      );
      const stackTop = stackedTop(anchors, own, [...others, ...this.wide]);
      const place = {
        ...layout.tableFrames(region, stackTop === undefined ? start.anchorY : y),
        y: stackTop === undefined ? start.anchorY : y,
        x: region.x,
        ...(stackTop === undefined ? { shiftX: start.dx } : { stackTop }),
      };
      const fragment = this.wholeAt(tableContentOf(profile), place, region, purpose);
      if (!fragment) continue;
      stand.push({
        ...fragment,
        floatingWrap: wrapOf(own, region),
      });
    }
    return stand;
  }

  /** The note references in the tables that stand with an anchor at `y`. */
  cites(anchor: string, y: number, region: ColumnRegion): readonly RowReference[] {
    const { options, displayMode, authorFilter } = this.layout.context;
    const { compatibilityMode } = options;
    const tables = this.waitingFor(anchor).map(({ own }) => own.table);
    if (!tables.some(citesNotes)) return [];
    const ownMarks = new Map(
      tables.flatMap((table) => [...ownMarkReferences(table, displayMode, authorFilter)])
    );
    const height = this.layout.tableFrames(region, y).verticalFrames.margin.height;
    return this.standAt(anchor, y, region).flatMap(({ rows, box }) =>
      noteReferencesBesideText(rows, {
        ...{ blockTop: box.y, pageHeight: height, compatibilityMode, ownMarks },
      })
    );
  }

  /** One table at its place, with room in its cells for the drawings that they anchor. */
  private wholeAt(
    content: TableContent,
    place: WholeTablePlace,
    region: ColumnRegion,
    purpose: 'ask' | 'publish'
  ): TableFragmentRecord | null {
    for (;;) {
      const cells = this.page.cellsOf(content.table.id, region);
      if (!cells) return wholeTable(content, place);
      const fragment = wholeTable(contentBeside(content, cells.beside), place);
      const settles = cells.settles();
      if (!settles || purpose === 'ask') cells.forget();
      if (settles) return fragment;
    }
  }

  /** The zones around an anchor that starts at `y`, with those of the tables that wait for it. */
  zonesAt(
    anchor: string,
    y: number,
    region: ColumnRegion,
    zones: readonly ExclusionZone[]
  ): readonly ExclusionZone[] {
    const stand = this.standAt(anchor, y, region);
    if (stand.length === 0) return zones;
    const names = new Set(stand.map(({ tableId }) => tableZoneName(tableId)));
    const others = zones.filter(({ drawingNodeId }) => !names.has(drawingNodeId));
    return zonesOf(stand, others, this.layout.exclusionColumns(region.section));
  }

  /** The anchor stands at `y`, so the tables that wait for it go on the page. */
  publish(anchor: string, y: number, region: ColumnRegion): void {
    const stand = this.standAt(anchor, y, region, 'publish');
    for (const fragment of stand) {
      this.placed.push(fragment);
      this.sections.push(region.section);
      this.tops.set(fragment.tableId, this.page.anchorTop(fragment.tableId) ?? y);
    }
    const here = new Set(this.waitingFor(anchor));
    this.waiting = this.waiting.filter((item) => !here.has(item));
  }

  /** Puts the same tables where they stand with the paragraphs of their frames. */
  replaceFrom(first: number, fragments: readonly BlockFragmentRecord[]): void {
    const own = fragments.flatMap((one) => (one.kind === 'table' ? one : []));
    this.placed.splice(first, own.length, ...own);
  }

  /** `others` with one zone for each table on the page. */
  withZones(others: readonly ExclusionZone[]): readonly ExclusionZone[] {
    let zones = others;
    const all = [
      ...this.placed.map((fragment, at) => ({ fragment, section: this.sections[at]! })),
      ...this.inFlow,
    ];
    for (const section of new Set(all.map((one) => one.section))) {
      const own = all.flatMap((one) => (one.section === section ? one.fragment : []));
      zones = zonesOf(own, zones, this.layout.exclusionColumns(section));
    }
    return zones;
  }

  /** The tables whose anchor is on a later page, in order. */
  get rest(): readonly CarriedFloat[] {
    const waiting = this.waiting.map(({ block: { id }, own }) => ({
      id,
      kind: 'table' as const,
      moves: 0,
      anchor: own.table,
    }));
    return [...this.owed, ...waiting];
  }

  mark(): TablesState {
    return {
      waiting: this.waiting,
      placed: this.placed.length,
      inFlow: this.inFlow.length,
      wide: this.wide.length,
      owed: this.owed.length,
    };
  }

  reset({ waiting, placed, inFlow, wide, owed }: TablesState): void {
    this.owed.length = owed;
    this.inFlow.length = inFlow;
    this.wide.length = wide;
    this.waiting = waiting;
    this.placed.length = placed;
    this.sections.length = placed;
  }
}

const wrapOf = (
  { anchorId, float, sourceIndex }: PositionedTableAnchor,
  { column }: ColumnRegion
): NonNullable<PositionedRun['wrap']> => ({
  ...{ anchorId, float },
  columnIndex: column,
  sourceOrder: sourceIndex,
});

const zonesOf = (
  fragments: readonly TableFragmentRecord[],
  others: readonly ExclusionZone[],
  columns: ExclusionColumnLayout
): readonly ExclusionZone[] =>
  addFloatingTableExclusions([{ fragments }], new Map([[0, others]]), columns).get(0) ?? others;