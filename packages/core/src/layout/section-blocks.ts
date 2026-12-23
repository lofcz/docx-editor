// The blocks of one section, prepared for its flow.
//
// A pass prepares the blocks that changed since the last one and keeps the entry of every other
// block. An entry says what a block is on its own. What its neighbours change, such as the space
// between two paragraphs of one style, is read where two blocks meet.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { changedRun, type BlockRun } from './block-run.ts';
import type { LayoutSteps } from './layout-steps.ts';
import { resolveListAutoSpacing } from './list-auto-spacing.ts';
import { numberedParagraphsOfBlock } from './list-block-paragraphs.ts';
import type { ResolvedListItem } from './list-resolve.ts';
import { savedBreakAfterMark } from './saved-page-boundary.ts';
import { blockReservationToken } from './block-reservations.ts';
import { sectionPrepassInputsMatch, type SectionPrepassInputs } from './section-prepass-inputs.ts';
import type { PreparedBlock, SectionPrepass } from './section-prepass-types.ts';

type ListItems = ReadonlyMap<string, ResolvedListItem> | undefined;

/** The prepared blocks of a section, and what they were prepared with. */
export interface SectionBlocks extends SectionPrepassInputs {
  readonly bodies: readonly OoxmlElement[];
  readonly listItems: ListItems;
  readonly prepared: readonly PreparedBlock[];
  /** Bare marks in front of text that a recorded page break opens (`saved-page-boundary.ts`). */
  readonly savedMarks: number;
  /** The run that differs from an earlier version of `prepared` (see {@link preparedRun}). */
  readonly change: { readonly from: readonly PreparedBlock[]; readonly run: BlockRun } | null;
  /** What the old driver reads of the whole section. It goes with the driver. */
  driven?: SectionPrepass;
}

/** The run in which the blocks differ from those that a reader took before. */
export const preparedRun = (
  before: readonly PreparedBlock[],
  { change, prepared }: SectionBlocks
): BlockRun =>
  before !== prepared && change?.from === before ? change.run : changedRun(before, prepared);

/** What a pass prepares the blocks of its section from. */
export interface SectionSource {
  readonly bodies: readonly OoxmlElement[];
  readonly listItems: ListItems;
  readonly inputs: SectionPrepassInputs;
  readonly lineUnitPt: number | undefined;
  /** Reads ahead what the changed blocks take long to prepare from. */
  open(changed: readonly OoxmlElement[]): LayoutSteps<void>;
  prepare(block: OoxmlElement): PreparedBlock;
}

/**
 * Whether a block that both versions hold keeps its entry. Null when the inputs differ in more
 * than the list items or the room that the view keeps around single blocks. `every`: all do.
 */
function keepsEntry(
  previous: SectionBlocks,
  { inputs, listItems }: SectionSource
): ((block: OoxmlElement) => boolean) | 'every' | null {
  const [before, after] = [previous.listItems, listItems];
  if (sectionPrepassInputsMatch(previous, inputs)) {
    if (before === after) return 'every';
    const sameItem = ({ id }: { readonly id: string }): boolean =>
      before?.get(id) === after?.get(id);
    return (block) =>
      block.kind === 'table'
        ? numberedParagraphsOfBlock(block, inputs.styleCascade).every(sameItem)
        : sameItem(block);
  }
  const { blockReservations, projectionEpoch } = previous;
  if (
    before === after &&
    sectionPrepassInputsMatch(previous, { ...inputs, blockReservations, projectionEpoch })
  )
    return ({ id }) =>
      blockReservationToken(blockReservations, id) ===
      blockReservationToken(inputs.blockReservations, id);
  return null;
}

/** The marks among `[from, to)` that stand in front of a recorded page break. */
function savedMarksIn(
  prepared: readonly PreparedBlock[],
  from: number,
  to: number,
  { inputs, lineUnitPt }: SectionSource
): number {
  let marks = 0;
  for (let at = Math.max(0, from); at < Math.min(to, prepared.length - 1); at += 1) {
    const spaceBefore = (): number => {
      const first = Math.max(0, at - 1);
      const near = prepared.slice(first, at + 2);
      const mark = resolveListAutoSpacing(near, lineUnitPt, inputs.styleCascade, false)[at - first];
      return mark?.kind === 'paragraph' ? mark.spacing.before : 0;
    };
    if (savedBreakAfterMark(prepared[at]!, prepared[at + 1], spaceBefore)) marks += 1;
  }
  return marks;
}

/** The blocks of this pass. They are `previous` when nothing changed. */
export function* sectionBlocks(
  previous: SectionBlocks | null | undefined,
  source: SectionSource
): LayoutSteps<SectionBlocks> {
  const { bodies, listItems, inputs } = source;
  const stays = previous ? keepsEntry(previous, source) : null;
  const known = stays ? previous! : null;
  const each = typeof stays === 'function' ? stays : undefined;
  const run = changedRun(known?.bodies ?? [], bodies, each);
  const nothing = known !== null && run.from === run.before && run.from === run.after;
  if (nothing && listItems === known.listItems && sectionPrepassInputsMatch(known, inputs))
    return known;
  if (nothing)
    return {
      ...inputs,
      bodies,
      listItems,
      prepared: known.prepared,
      savedMarks: known.savedMarks,
      change: null,
    };

  yield* source.open(bodies.slice(run.from, run.after));
  const made: PreparedBlock[] = [];
  for (let at = run.from; at < run.after; at += 1) {
    if (made.length > 0 && made.length % 128 === 0) yield;
    made.push(source.prepare(bodies[at]!));
  }
  const old = known?.prepared ?? [];
  const prepared = known ? [...old.slice(0, run.from), ...made, ...old.slice(run.before)] : made;
  // The block before the run has another neighbour, and so has the block after it.
  const marksOf = (blocks: readonly PreparedBlock[], end: number): number =>
    savedMarksIn(blocks, run.from - 1, end + 1, source);
  const savedMarks =
    (known ? known.savedMarks - marksOf(old, run.before) : 0) + marksOf(prepared, run.after);
  const change = known ? { from: old, run } : null;
  return { ...inputs, bodies, listItems, prepared, savedMarks, change };
}
