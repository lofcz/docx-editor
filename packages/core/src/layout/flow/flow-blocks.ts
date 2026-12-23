// The blocks of one section as the flow reads them, from the section's prepared blocks.
//
// A block that did not change, with neighbours that did not change, stays the same object. The
// flow finds the changed run by that.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { insetTableColumn, paragraphRoom } from '../block-reservations.ts';
import { changedRun } from '../block-run.ts';
import type { BlockBox } from '../boxes/block-box.ts';
import { blockTokens } from '../boxes/block-tokens.ts';
import { spaceBeside } from '../boxes/neighbour-spacing.ts';
import type { ParagraphBox, ParagraphBoxes } from '../boxes/paragraph-boxes.ts';
import type { ParagraphLinesContext } from '../boxes/paragraph-lines.ts';
import { TableBoxes } from '../boxes/table-boxes.ts';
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

const sameRoom = (left: FlowBlock['room'], right: FlowBlock['room']): boolean =>
  left === right ||
  (left?.top === right?.top && left?.after === right?.after && left?.bottom === right?.bottom);

interface Version {
  readonly section: PreparedSection;
  readonly environment: string;
  readonly blocks: readonly FlowBlock[];
}

export class FlowBlocks {
  private readonly tables = new TableBoxes();
  private last: Version | null = null;
  private withoutText: FlowBlock | null = null;

  constructor(
    private readonly id: string,
    private readonly opensDocument: boolean
  ) {}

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
    const { prepared, boxes, context, listItems } = section;
    const own = `${boxes.inputs.environment}\0${environment}`;
    this.tables.enter({ deps: section.tables, environment: boxes.inputs.environment });
    const last = this.last?.environment === own ? this.last : null;
    const [was, known] = [last?.section.prepared ?? [], last?.blocks ?? []];
    const items = last?.section.listItems;
    const sameItem = (entry: PreparedBlock): boolean =>
      entry.kind === 'table' ||
      items?.get(entry.paragraph.id) === listItems?.get(entry.paragraph.id);
    const run = changedRun(was, prepared, items === listItems ? undefined : sameItem);
    const reservations = context.options.blockReservations;
    const viewStays = last?.section.context.options.blockReservations === reservations;
    const { changedNotes } = options;
    const refersToChange = ({ box: { profile } }: FlowBlock): boolean =>
      changedNotes.size > 0 &&
      (profile.kind === 'table' || profile.notes.some(({ note }) => changedNotes.has(note)));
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
    const made = prepared
      .slice(run.from, run.after)
      .map((entry) =>
        entry.kind === 'table'
          ? this.tableBox(section, entry.table)
          : boxes.boxOf(
              entry,
              undefined,
              earlier.get(entry.paragraph.id)?.box as ParagraphBox | undefined
            )
      );
    const count = prepared.length;
    const moved = run.after - run.before;
    const oldAt = (at: number): FlowBlock | undefined => {
      if (at < run.from) return known[at];
      // In the run a block can be the one that it was: a list item with another number.
      return at < run.after ? earlier.get(made[at - run.from]!.input.block) : known[at - moved];
    };
    const boxAt = (at: number): BlockBox | undefined => made[at - run.from] ?? oldAt(at)?.box;
    const make = (at: number, old: FlowBlock | undefined): FlowBlock => {
      const box = boxAt(at)!;
      const space = spaceBeside(
        boxAt(at - 1)?.profile.rules,
        box.profile.rules,
        boxAt(at + 1)?.profile.rules,
        { spacesAddUp: options.spacesAddUp, opensDocument: this.opensDocument && at === 0 }
      );
      const room = this.roomOf(section, prepared[at]!, box, options.pageHeight);
      const [opensSection, closesSection] = [at === 0, at === count - 1];
      const recorded = savedBreakAfterMark(prepared[at]!, prepared[at + 1], () => space.before);
      return old?.box === box &&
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
      const old = oldAt(at);
      const block = make(at, old);
      anew.push(block === old && refersToChange(block) ? { ...block } : block);
    }
    const blocks = all ? anew : known.slice(0, from).concat(anew, known.slice(to - moved));
    this.last = { section, environment: own, blocks };
    return blocks;
  }

  /** The one block of the section when it holds no text. */
  empty(width: number): FlowBlock {
    if (this.withoutText?.box.input.widthPt !== width)
      this.withoutText = emptySection(this.id, width);
    return this.withoutText;
  }

  private tableBox(section: PreparedSection, table: OoxmlElement): BlockBox {
    const { left, width } = tableColumn(section, table.id);
    const { options, refFields } = section.context;
    const tokens = blockTokens(table, options, refFields);
    return this.tables.boxOf(table, width, left - section.column.left, tokens);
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
