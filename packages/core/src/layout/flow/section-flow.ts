// One section of today's driver on the new page flow.
//
// The driver prepares the blocks of the section and knows its geometry and furniture; the flow
// fills the pages. This connection goes when the story flow reads the story itself.

import type { ParagraphBox, ParagraphBoxes } from '../boxes/paragraph-boxes.ts';
import type { ParagraphLinesContext } from '../boxes/paragraph-lines.ts';
import { paragraphFragment, type FragmentPlace } from '../boxes/paragraph-fragment.ts';
import { insetTableColumn, paragraphRoom } from '../block-reservations.ts';
import type { BlockBox, TableProfile } from '../boxes/block-box.ts';
import { TableBoxes } from '../boxes/table-boxes.ts';
import { spaceBeside } from '../boxes/neighbour-spacing.ts';
import { fillGroupJoins } from '../cell-border-groups.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import type { PageGeometry } from '../page-geometry.ts';
import type { PreparedBlock } from '../section-prepass-types.ts';
import type { PageRecord } from '../semantic-records.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { pageFiller } from './fill/fill-page.ts';
import type { FlowRules } from './fill/flow-rules.ts';
import { tableFragment } from './fill/table-rows.ts';
import { lineAt, lineCount } from './fill/line-runs.ts';
import type { LegacyFlowFeature } from './legacy-routes.ts';
import { legacyFeatureOfBlock, legacyFeatureOfBox } from './section-route.ts';
import type {
  FlowBlock,
  FlowFacts,
  PageEnvironment,
  SectionFlow as SectionFacts,
} from './page-filler.ts';
import { StoryFlow, type FlowStory } from './story-flow.ts';
import { PageRecords, type PlacedPart, type RecordSource } from './view/page-records.ts';

/** What the driver knows of the section in one pass. */
export interface SectionPass {
  readonly prepared: readonly PreparedBlock[];
  readonly boxes: ParagraphBoxes;
  readonly context: ParagraphLinesContext;
  readonly listItems: ReadonlyMap<string, ResolvedListItem> | undefined;
  /** What tables are placed with, without a place in the flow (`stillTableDeps`). */
  readonly tables: TableFlowDeps;
  readonly rules: FlowRules;
  readonly geometry: PageGeometry;
  readonly column: { readonly left: number; readonly width: number };
  /** The height of the text area on a page of the section. */
  heightOf(page: number): number;
  /** Header, footer and borders of the pages, as one value to compare. */
  readonly shell: string;
  joins(before: PreparedBlock | undefined, block: PreparedBlock | undefined): boolean;
  page: RecordSource['page'];
  drawings(page: number): Pick<FragmentPlace, 'clipDrawing' | 'pageClip'>;
}

const SECTION = 'section';

/** The column that a table stands in: the view can keep room beside it. */
function tableColumn({ context, column }: SectionPass, table: string) {
  const { columnLeft, columnWidth } = insetTableColumn(
    context.options,
    table,
    () => column.width,
    () => column.left
  );
  return { left: columnLeft(), width: columnWidth() };
}

const sameRoom = (left: FlowBlock['room'], right: FlowBlock['room']): boolean =>
  left === right ||
  (left?.top === right?.top && left?.after === right?.after && left?.bottom === right?.bottom);

export class SectionFlow {
  private flow: StoryFlow | null = null;
  private readonly tables = new TableBoxes();
  private records = new PageRecords();
  private last: { readonly pass: SectionPass; readonly blocks: readonly FlowBlock[] } | null = null;
  private environment = '';
  /** The pages of the last update, as the flow made them. */
  pages: readonly PageRecord[] = [];

  /** What the last update did, for the session's statistics: pages filled, and parts made. */
  filled = 0;
  placed = 0;
  get kept(): number {
    return this.records.kept;
  }

  /** A block that the flow does not lay out yet. While it stays, the section is refused. */
  private refusal: { readonly entry: PreparedBlock; readonly feature: LegacyFlowFeature } | null =
    null;
  get refused(): LegacyFlowFeature | null {
    return this.refusal?.feature ?? null;
  }

  /**
   * The pages of the section, or null when a block needs today's driver (`refused`). They are
   * the same array when nothing changed.
   */
  update(pass: SectionPass): readonly PageRecord[] | null {
    if (this.refusal && pass.prepared.includes(this.refusal.entry)) return null;
    this.refusal = null;
    for (const entry of pass.prepared) {
      const feature = legacyFeatureOfBlock(entry, pass.context.options.inlineDrawingLayout);
      if (feature) return this.refuse(entry, feature);
    }
    const environment = `${pass.boxes.inputs.environment}\0${JSON.stringify([pass.rules, pass.geometry, pass.column, [0, 1, 2, 3].map((page) => pass.heightOf(page))])}`;
    const same = this.last !== null && this.environment === environment;
    this.tables.enter({ deps: pass.tables, environment: pass.boxes.inputs.environment });
    const blocks = this.blocksOf(pass, same ? this.last : null);
    if (!blocks) return null;
    this.filled = 0;
    this.placed = 0;
    const sameShell = this.last?.pass.shell === pass.shell;
    if (same && sameShell && blocks === this.last!.blocks) {
      this.last = { pass, blocks };
      return this.pages;
    }
    const story = this.storyOf(pass, blocks);
    if (same && this.flow) this.flow.follow(story);
    else {
      this.flow = new StoryFlow(story, pageFiller(pass.rules));
      this.records = new PageRecords();
    }
    this.environment = environment;
    this.last = { pass, blocks };
    while (this.flow.step() >= 0) this.filled += 1;
    this.pages = this.records.update(this.flow, this.recordsOf(pass), sameShell);
    this.placed = this.records.made;
    return this.pages;
  }

  private refuse(entry: PreparedBlock, feature: LegacyFlowFeature): null {
    this.refusal = { entry, feature };
    this.pages = [];
    this.flow = null;
    this.last = null;
    return null;
  }

  /** The blocks of this pass. A block that did not change, nor its neighbours, is the same. */
  private blocksOf(
    pass: SectionPass,
    last: { readonly pass: SectionPass; readonly blocks: readonly FlowBlock[] } | null
  ): readonly FlowBlock[] | null {
    const { prepared, boxes, context, listItems, rules, heightOf } = pass;
    const was = last?.pass.prepared ?? [];
    const known = last?.blocks ?? [];
    const stays = (before: number, at: number): boolean => {
      const [old, entry] = [was[before], prepared[at]];
      if (!old || old !== entry) return false;
      if (entry.kind !== 'paragraph' || last!.pass.listItems === listItems) return true;
      const { id } = entry.paragraph;
      return last!.pass.listItems?.get(id) === listItems?.get(id);
    };
    const least = Math.min(was.length, prepared.length);
    let from = 0;
    while (from < least && stays(from, from)) from += 1;
    const viewStays =
      last?.pass.context.options.blockReservations === context.options.blockReservations;
    if (viewStays && from === was.length && from === prepared.length) return known;
    let end = 0;
    while (end < least - from && stays(was.length - 1 - end, prepared.length - 1 - end)) end += 1;
    const next = prepared.length - end;
    const earlier = new Map(known.slice(from, was.length - end).map(({ id, box }) => [id, box]));
    const made: BlockBox[] = [];
    for (const entry of prepared.slice(from, next)) {
      if (entry.kind === 'table') {
        made.push(this.tables.boxOf(entry.table, tableColumn(pass, entry.table.id).width));
        continue;
      }
      const before = earlier.get(entry.paragraph.id) as ParagraphBox | undefined;
      const box = boxes.boxOf(entry, undefined, before);
      const feature = legacyFeatureOfBox(box);
      if (feature) return this.refuse(entry, feature);
      made.push(box);
    }
    const boxesOf = [
      ...known.slice(0, from).map(({ box }) => box),
      ...made,
      ...known.slice(was.length - end).map(({ box }) => box),
    ];
    const count = boxesOf.length;
    const reservations = context.options.blockReservations;
    const roomOf = (at: number): FlowBlock['room'] => {
      const entry = prepared[at]!;
      const { profile } = boxesOf[at]!;
      if (!reservations || entry.kind === 'table' || profile.kind === 'table') return undefined;
      const lines = [...profile.lines.heights].map((height) => ({ height }));
      const room = paragraphRoom(context.options, entry, lines, () => heightOf(0), false);
      return room.top || room.after || room.bottom ? room : undefined;
    };
    const make = (at: number, old: FlowBlock | undefined): FlowBlock => {
      const box = boxesOf[at]!;
      const space = spaceBeside(
        boxesOf[at - 1]?.profile.rules,
        box.profile.rules,
        boxesOf[at + 1]?.profile.rules,
        { spacesAddUp: rules.spacesAddUp, opensDocument: at === 0 }
      );
      const room = roomOf(at);
      const [opensSection, closesSection] = [at === 0, at === count - 1];
      if (
        old?.box === box &&
        old.space.before === space.before &&
        old.space.after === space.after &&
        sameRoom(old.room, room) &&
        old.opensSection === opensSection &&
        old.closesSection === closesSection
      )
        return old;
      return {
        id: box.input.block,
        box,
        space,
        ...(room ? { room } : {}),
        section: SECTION,
        opensSection,
        closesSection,
      };
    };
    return boxesOf.map((_, at) => {
      const old = at < from ? known[at] : at >= next ? known[at - count + was.length] : undefined;
      // Only the blocks beside the changed run have new neighbours.
      return old && viewStays && at !== from - 1 && at !== next ? old : make(at, old);
    });
  }

  private storyOf(
    { geometry, heightOf, column }: SectionPass,
    blocks: readonly FlowBlock[]
  ): FlowStory {
    const { top, bottom } = geometry.margin;
    const flow: SectionFacts = {
      columns: [{ x: column.left, width: column.width }],
      separator: false,
      left: geometry.margin.left,
      sharesSheet: false,
      balances: false,
    };
    // The features that ask for more stay with today's driver (`section-route.ts`).
    const facts = { section: () => flow } as Partial<FlowFacts> as FlowFacts;
    return {
      blocks,
      facts,
      environmentOf: (section, { index }): PageEnvironment => {
        const height = heightOf(index);
        return {
          key: String(height),
          section,
          geometry,
          variant: 'default',
          headerBottom: geometry.height - top - bottom - height,
          footerTop: 0,
          notesRestart: 'continuous',
        };
      },
    };
  }

  private recordsOf(pass: SectionPass): RecordSource {
    const { prepared, boxes, context, listItems, column, joins } = pass;
    const flow = this.flow!;
    return {
      page: pass.page,
      neighboursOf(position) {
        const [above, own, below] = [
          prepared[position - 1],
          prepared[position],
          prepared[position + 1],
        ];
        const [continuesAbove, continuesBelow] = [joins(above, own), joins(own, below)];
        return {
          continuesAbove,
          continuesBelow,
          fillContinuesAbove: fillGroupJoins(above, own, continuesAbove),
          fillContinuesBelow: fillGroupJoins(own, below, continuesBelow),
        };
      },
      fragment({ block, placed, index, neighbours, page, opensPage }: PlacedPart) {
        const entry = prepared[flow.positionOf(block.id)]!;
        const { profile } = block.box;
        if (entry.kind === 'table' || profile.kind === 'table') {
          const { left } = tableColumn(pass, block.id);
          const place = { y: placed.y, bottom: pass.heightOf(page), pageHoldsContent: !opensPage };
          const record = tableFragment(profile as TableProfile, placed, place, left);
          if (!record) throw new Error('A part of a table without rows');
          return { ...record, id: `${block.id}#f${index}`, fragmentIndex: index };
        }
        const box = boxes.boxOf(entry);
        return paragraphFragment(
          {
            entry,
            lines: boxes.linesOf(box, entry),
            from: lineAt(profile.lines, placed.from),
            to: placed.to ? lineAt(profile.lines, placed.to) : lineCount(profile.lines),
            placed,
            spaceAfter: block.space.after,
            listItem: listItems?.get(entry.paragraph.id) ?? entry.listItem,
          },
          {
            index,
            ...neighbours,
            columnLeft: column.left,
            columnWidth: column.width,
            bottom: pass.heightOf(page),
            opensPage,
            roomBelow: block.room?.bottom ?? 0,
            ...pass.drawings(page),
          },
          context
        );
      },
    };
  }
}
