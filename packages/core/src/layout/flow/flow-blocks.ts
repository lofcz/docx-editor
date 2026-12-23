// The blocks of one section as the flow reads them, from the section's prepared blocks.
//
// A block that did not change, with neighbours that did not change, stays the same object. The
// flow finds the changed run by that.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { insetTableColumn, paragraphRoom, reservationTokenOf } from '../block-reservations.ts';
import { changedRun, withRun } from '../block-run.ts';
import type { BlockBox } from '../boxes/block-box.ts';
import { blockTokens, rowTokens } from '../boxes/block-tokens.ts';
import { spaceBeside } from '../boxes/neighbour-spacing.ts';
import type { ParagraphBox, ParagraphBoxes } from '../boxes/paragraph-boxes.ts';
import type { ParagraphLinesContext } from '../boxes/paragraph-lines.ts';
import { TableBoxes } from '../boxes/table-boxes.ts';
import { instanceParts } from '../note-projection.ts';
import { savedBreakAfterMark } from '../saved-page-boundary.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import type { PreparedBlock } from '../section-prepass-types.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import type { FlowBlock } from './page-filler.ts';
import { emptySection } from './plain-block.ts';

/** A section of the story: its blocks, and what each of them was prepared with. */
export interface PreparedSection {
  readonly prepared: readonly PreparedBlock[];
  readonly boxes: ParagraphBoxes;
  readonly context: ParagraphLinesContext;
  readonly listItems: ReadonlyMap<string, ResolvedListItem> | undefined;
  /** What tables are placed with, without a place in the flow (`tableInputsOf`). */
  readonly tables: TableFlowDeps;
  /** Its first column. */
  readonly column: { readonly left: number; readonly width: number };
  /** Whether two neighbours share the frame of their borders. */
  joins(before: PreparedBlock | undefined, block: PreparedBlock | undefined): boolean;
}

/** The column that a table stands in: the view can keep room beside it. */
export function tableColumn(
  { context, column }: Pick<PreparedSection, 'context' | 'column'>,
  table: string
): { readonly left: number; readonly width: number } {
  const { columnLeft, columnWidth } = insetTableColumn(
    context.options,
    table,
    () => column.width,
    () => column.left
  );
  return { left: columnLeft(), width: columnWidth() };
}

const idOf = (entry: PreparedBlock): string =>
  entry.kind === 'table' ? entry.table.id : entry.paragraph.id;

const sameRoom = (left: FlowBlock['room'], right: FlowBlock['room']): boolean =>
  left === right ||
  (left?.top === right?.top && left?.after === right?.after && left?.bottom === right?.bottom);

/** What follows from the lines of a block. */
type Measured = Pick<FlowBlock, 'box' | 'space' | 'room'>;

/**
 * A block that is new in the story. Its lines are broken when a page asks for it: after a large
 * paste or at an opening, the pages in view stand before the paragraphs below them are measured.
 */
class LaterBlock implements FlowBlock {
  private made: Measured | null = null;

  constructor(
    readonly id: string,
    readonly section: string,
    readonly opensSection: boolean,
    readonly closesSection: boolean,
    private make: (() => Measured) | null
  ) {}

  /** Whether nobody asked for its box yet. */
  static waits(block: FlowBlock | undefined): boolean {
    return block instanceof LaterBlock && block.made === null;
  }

  /** Its box, when somebody asked for it. */
  static boxAtHand(block: FlowBlock | undefined): BlockBox | undefined {
    return block instanceof LaterBlock ? block.made?.box : block?.box;
  }

  get box(): BlockBox {
    return this.done().box;
  }

  get space(): FlowBlock['space'] {
    return this.done().space;
  }

  get room(): FlowBlock['room'] {
    return this.done().room;
  }

  private done(): Measured {
    if (!this.made) {
      this.made = this.make!();
      // It holds the version that the block came with.
      this.make = null;
    }
    return this.made;
  }
}

/** The same block as another object: its pages are filled again. */
const asNew = ({ id, box, space, room, section, ...rest }: FlowBlock): FlowBlock => ({
  id,
  box,
  space,
  ...(room ? { room } : {}),
  section,
  opensSection: rest.opensSection,
  closesSection: rest.closesSection,
  ...(rest.beforeRecordedBreak ? { beforeRecordedBreak: true as const } : {}),
});

interface Version {
  readonly section: PreparedSection;
  readonly environment: string;
  readonly blocks: readonly FlowBlock[];
}

export class FlowBlocks {
  /** The box of a table follows from the table and the pass, so copies share them. */
  private readonly tables: TableBoxes;
  private last: Version | null;
  private withoutText: FlowBlock | null;

  constructor(
    private readonly id: string,
    private readonly opensDocument: boolean,
    of?: FlowBlocks
  ) {
    this.tables = of?.tables ?? new TableBoxes();
    this.last = of?.last ?? null;
    this.withoutText = of?.withoutText ?? null;
  }

  /** The same blocks, for a version to go on from while this object stays with its own. */
  copy(): FlowBlocks {
    return new FlowBlocks(this.id, this.opensDocument, this);
  }

  /**
   * The blocks of this version. `environment` names what pages read of the section beside its
   * blocks: with another one every block is new, so the pages of the section are filled again.
   */
  update(
    section: PreparedSection,
    environment: string,
    options: {
      readonly spacesAddUp: boolean;
      readonly pageHeight: number;
      /** Notes with another text than in the last version: their pages have to be filled again. */
      readonly changedNotes: ReadonlySet<string>;
    }
  ): readonly FlowBlock[] {
    const { prepared, boxes, context } = section;
    const own = `${boxes.inputs.environment}\0${environment}`;
    this.tables.enter({ deps: section.tables, environment: boxes.inputs.environment });
    const last = this.last?.environment === own ? this.last : null;
    const [was, known] = [last?.section.prepared ?? [], last?.blocks ?? []];
    // A block with another number of another width was prepared again, so it is another entry.
    const run = changedRun(was, prepared);
    const reservations = context.options.blockReservations;
    const viewStays = last?.section.context.options.blockReservations === reservations;
    const { changedNotes } = options;
    const refersToChange = ({ box: { profile } }: FlowBlock): boolean =>
      changedNotes.size > 0 &&
      (profile.kind === 'table' ||
        profile.notes.some(({ note }) => changedNotes.has(instanceParts(note).scopeId)));
    if (
      last &&
      viewStays &&
      changedNotes.size === 0 &&
      run.from === run.before &&
      run.from === run.after
    ) {
      this.last = { section, environment: own, blocks: known };
      return known;
    }

    const earlier = new Map(known.slice(run.from, run.before).map((block) => [block.id, block]));
    const made = new Map<number, BlockBox>();
    /** The box of a block that this version makes. */
    const madeAt = (at: number): BlockBox => {
      let box = made.get(at);
      if (!box) made.set(at, (box = this.boxOf(section, prepared[at]!, earlier)));
      return box;
    };
    const count = prepared.length;
    const moved = run.after - run.before;
    const oldAt = (at: number): FlowBlock | undefined => {
      if (at < run.from) return known[at];
      // In the run a block can be the one that it was: a list item with another number.
      return at < run.after ? earlier.get(idOf(prepared[at]!)) : known[at - moved];
    };
    const boxAt = (at: number): BlockBox | undefined => {
      const old = oldAt(at);
      return (at >= run.from && at < run.after) || LaterBlock.waits(old) ? madeAt(at) : old?.box;
    };
    const spaceAt = (at: number, box: BlockBox): FlowBlock['space'] =>
      spaceBeside(boxAt(at - 1)?.profile.rules, box.profile.rules, boxAt(at + 1)?.profile.rules, {
        spacesAddUp: options.spacesAddUp,
        opensDocument: this.opensDocument && at === 0,
      });
    /** The block at a place where no block of the last version stands. */
    const later = (at: number): FlowBlock =>
      new LaterBlock(idOf(prepared[at]!), this.id, at === 0, at === count - 1, () => {
        const box = boxAt(at)!;
        const room = this.roomOf(section, prepared[at]!, box, options.pageHeight);
        return { box, space: spaceAt(at, box), ...(room ? { room } : {}) };
      });
    /** A new block waits, and one that nobody asked for goes on waiting. */
    const canWait = (at: number): boolean => {
      const old = oldAt(at);
      return (
        (!old || LaterBlock.waits(old)) &&
        !savedBreakAfterMark(prepared[at]!, prepared[at + 1], () => 0)
      );
    };
    const make = (at: number, old: FlowBlock | undefined): FlowBlock => {
      const box = boxAt(at)!;
      const space = spaceAt(at, box);
      const room = this.roomOf(section, prepared[at]!, box, options.pageHeight);
      const [opensSection, closesSection] = [at === 0, at === count - 1];
      const recorded = savedBreakAfterMark(prepared[at]!, prepared[at + 1], () => space.before);
      return LaterBlock.boxAtHand(old) === box &&
        old !== undefined &&
        old.space.before === space.before &&
        old.space.after === space.after &&
        sameRoom(old.room, room) &&
        old.opensSection === opensSection &&
        old.closesSection === closesSection &&
        (old.beforeRecordedBreak ?? false) === recorded
        ? old
        : {
            id: box.input.block,
            box,
            space,
            ...(room ? { room } : {}),
            section: this.id,
            opensSection,
            closesSection,
            ...(recorded ? { beforeRecordedBreak: true as const } : {}),
          };
    };
    // Only the blocks beside the changed run have new neighbours.
    const all = !viewStays || changedNotes.size > 0;
    const from = all ? 0 : Math.max(0, run.from - 1);
    const to = all ? count : Math.min(count, run.after + 1);
    const anew: FlowBlock[] = [];
    for (let at = from; at < to; at += 1) {
      if (canWait(at)) {
        anew.push(later(at));
        continue;
      }
      const old = oldAt(at);
      const block = make(at, old);
      anew.push(block === old && refersToChange(block) ? asNew(block) : block);
    }
    const blocks = all ? anew : withRun(known, from, to - moved, anew);
    this.last = { section, environment: own, blocks };
    return blocks;
  }

  /** The names in the break cache of the lines in the cells of its tables. */
  cellBreakKeys(): Iterable<string> {
    return this.tables.breakKeys();
  }

  /** The one block of the section when it holds no text. */
  empty(width: number): FlowBlock {
    if (this.withoutText?.box.input.widthPt !== width)
      this.withoutText = emptySection(this.id, width);
    return this.withoutText;
  }

  private boxOf(
    section: PreparedSection,
    entry: PreparedBlock,
    earlier: ReadonlyMap<string, FlowBlock>
  ): BlockBox {
    if (entry.kind === 'table') return this.tableBox(section, entry.table);
    const before = LaterBlock.boxAtHand(earlier.get(entry.paragraph.id));
    return section.boxes.boxOf(entry, undefined, before as ParagraphBox | undefined);
  }

  private tableBox(section: PreparedSection, table: OoxmlElement): BlockBox {
    const { left, width } = tableColumn(section, table.id);
    const { options, refFields } = section.context;
    const tokens =
      blockTokens(table, options, refFields) + reservationTokenOf(options.blockReservations, table);
    return this.tables.boxOf(table, width, left - section.column.left, tokens, (row) =>
      rowTokens(row, options, refFields)
    );
  }

  private roomOf(
    { context }: PreparedSection,
    entry: PreparedBlock,
    { profile }: BlockBox,
    pageHeight: number
  ): FlowBlock['room'] {
    if (!context.options.blockReservations) return undefined;
    if (entry.kind === 'table' || profile.kind === 'table') return undefined;
    const lines = Array.from(profile.lines.heights, (height) => ({ height }));
    const room = paragraphRoom(context.options, entry, lines, () => pageHeight, false);
    return room.top || room.after || room.bottom ? room : undefined;
  }
}
