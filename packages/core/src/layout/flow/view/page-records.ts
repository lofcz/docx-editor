// The records of today's pages, made from the pages of the flow.
//
// A page that was not filled again keeps its record, and a part that stands where it stood keeps
// its fragment, so paint and caret see only what changed.

import { changedRun } from '../../block-run.ts';
import type { BlockFragmentRecord, PageRecord } from '../../semantic-records.ts';
import { carryTableFragmentFacts } from '../../table-fragment-facts.ts';
import type { FlowBlock, PageContent, PlacedBox } from '../page-filler.ts';
import type { StoryFlow, StoryPage } from '../story-flow.ts';
import { rememberMoved } from './same-content.ts';

/** What a fragment shows of the blocks beside it. */
export interface PartNeighbours {
  readonly continuesAbove: boolean;
  readonly continuesBelow: boolean;
  readonly fillContinuesAbove: boolean;
  readonly fillContinuesBelow: boolean;
}

export interface PlacedPart {
  readonly block: FlowBlock;
  /** The place of the block in the story. */
  readonly position: number;
  readonly placed: PlacedBox;
  /** The number of the part among the parts of its block. */
  readonly index: number;
  readonly neighbours: PartNeighbours;
  /** The page it stands on, and whether nothing stands above it there. */
  readonly page: number;
  readonly opensPage: boolean;
}

export interface RecordSource {
  neighboursOf(position: number): PartNeighbours;
  /**
   * Null for a part that the page shows elsewhere, as endnotes in their area. `before` is the
   * record of the same part at another height, when only that differs.
   */
  fragment(part: PlacedPart, before?: BlockFragmentRecord | null): BlockFragmentRecord | null;
  /** The record of a page with its fragments. */
  page(index: number, fragments: readonly BlockFragmentRecord[], content: PageContent): PageRecord;
}

interface MadePart {
  readonly part: PlacedPart;
  readonly fragment: BlockFragmentRecord | null;
}

interface MadePage {
  readonly content: PageContent;
  readonly parts: readonly MadePart[];
  readonly record: PageRecord;
}

function sameNeighbours(left: PartNeighbours, right: PartNeighbours): boolean {
  return (
    left === right ||
    (left.continuesAbove === right.continuesAbove &&
      left.continuesBelow === right.continuesBelow &&
      left.fillContinuesAbove === right.fillContinuesAbove &&
      left.fillContinuesBelow === right.fillContinuesBelow)
  );
}

/** The same lines or rows with the same room around them, wherever they stand on the page. */
function sameShape(left: PlacedBox, right: PlacedBox): boolean {
  if (left === right) return true;
  // A split row and lines beside a float belong to the page that made them.
  if (left.from.row || right.from.row || left.to?.row || right.to?.row) return false;
  return (
    left.beside === right.beside &&
    (!(left.ownRows || right.ownRows) || left.rows === right.rows) &&
    left.column === right.column &&
    left.keptBelow === right.keptBelow &&
    left.spaceBefore === right.spaceBefore &&
    left.opensWith === right.opensWith &&
    left.ruleRoom === right.ruleRoom &&
    left.closesWithRule === right.closesWithRule &&
    left.from.offset === right.from.offset &&
    left.from.skipped === right.from.skipped &&
    left.to?.offset === right.to?.offset &&
    left.to?.skipped === right.to?.skipped
  );
}

/** The name of a part by its block and the place where it starts. */
const startOf = ({ block, from }: PlacedBox): string =>
  `${block} ${from.offset}${from.row ? ` ${from.row.row}` : ''}`;

/** The place of a block. Most blocks of a page stand right after the one before them. */
function nextPosition(flow: StoryFlow, block: string, before: number | undefined): number {
  if (before !== undefined && flow.blockAt(before + 1)?.id === block) return before + 1;
  return flow.positionOf(block);
}

/** At most the height on the page differs. */
const sameButHeight = (left: PlacedPart, right: PlacedPart): boolean =>
  left.block === right.block &&
  left.index === right.index &&
  left.opensPage === right.opensPage &&
  sameShape(left.placed, right.placed) &&
  sameNeighbours(left.neighbours, right.neighbours);

export class PageRecords {
  private pages: readonly MadePage[] = [];
  /** The blocks of the last update. */
  private blocks: readonly FlowBlock[] = [];
  /** The last update made the records of every page, so all of them are of one version. */
  private wasWhole = false;

  /** Pages of the last update with the record they had. */
  kept = 0;
  /** Fragments made since the owner set it to 0. */
  made = 0;

  /**
   * The records of the first `count` pages of `flow`, in order. Without `sameShell` every page is
   * new. Until every page stands, the earlier records are kept: a page after them can still
   * stand, and a part of a replaced page can go on to a page that is not filled yet.
   */
  update(
    flow: StoryFlow,
    source: RecordSource,
    sameShell: boolean,
    count: number
  ): readonly PageRecord[] {
    const pages = flow.pages();
    const before = new Map(this.pages.map((page) => [page.content, page]));
    // A block outside the changed run is the same, and so are its neighbours beside that run.
    const run = changedRun(this.blocks, flow.blocks);
    // Behind a place that no page holds yet, others can still stand.
    const isWhole = flow.settled && count >= pages.length;
    const ofOneVersion = this.wasWhole;
    this.wasWhole = isWhole;
    // What stood in the last whole update can still stand behind a part of the pages.
    if (isWhole) this.blocks = flow.blocks;
    const reached = ({ placed }: PageContent): boolean =>
      placed.length > 0 &&
      flow.positionOf(placed[0]!.block) <= run.after &&
      flow.positionOf(placed[placed.length - 1]!.block) >= run.from - 1;
    const known = this.partsOfReplaced(pages);
    const made: MadePage[] = [];
    this.kept = 0;
    for (let index = 0; index < Math.min(count, pages.length); index += 1) {
      const { content } = pages[index]!;
      const first = this.firstIndex(content, made[index - 1]);
      const old = before.get(content);
      const stands =
        sameShell &&
        old !== undefined &&
        old.record.index === index &&
        (old.parts[0]?.part.index ?? 0) === first &&
        (!reached(content) ||
          old.parts.every(({ part }) => {
            const position = flow.positionOf(part.placed.block);
            return (
              flow.blockAt(position) === part.block &&
              sameNeighbours(source.neighboursOf(position), part.neighbours)
            );
          }));
      if (stands) {
        this.kept += 1;
        made.push(old);
        continue;
      }
      const parts: MadePart[] = [];
      for (const [at, placed] of content.placed.entries()) {
        const position = nextPosition(flow, placed.block, parts[at - 1]?.part.position);
        const block = flow.blockAt(position)!;
        const same = old?.parts[at] ?? known.get(startOf(placed));
        const isBesideRun = position >= run.from - 1 && position <= run.after;
        const part: PlacedPart = {
          block,
          position,
          placed,
          // A block that goes on in the next column has more than one part on the page.
          index:
            at === 0
              ? first
              : content.placed[at - 1]!.block === placed.block
                ? parts[at - 1]!.part.index + 1
                : 0,
          neighbours:
            ofOneVersion && !isBesideRun && same?.part.block === block
              ? same.part.neighbours
              : source.neighboursOf(position),
          page: index,
          opensPage: at === 0,
        };
        const moved = same !== undefined && sameButHeight(same.part, part);
        if (moved && same.part.placed.y === placed.y) {
          parts.push({ part, fragment: same.fragment });
          continue;
        }
        this.made += 1;
        const fragment = source.fragment(part, moved && sameShell ? same.fragment : null);
        if (moved && sameShell && same.part.page === index && same.fragment && fragment)
          rememberMoved(same.fragment, fragment);
        if (same?.fragment?.kind === 'table' && fragment?.kind === 'table')
          carryTableFragmentFacts(same.fragment, fragment);
        parts.push({ part, fragment });
      }
      const fragments = parts.flatMap(({ fragment }) => fragment ?? []);
      made.push({ content, parts, record: source.page(index, fragments, content) });
    }
    const stand = new Set(made.map(({ content }) => content));
    const waiting = isWhole || !sameShell ? [] : this.pages;
    this.pages = waiting.filter(({ content }) => !stand.has(content)).concat(made);
    return made.map(({ record }) => record);
  }

  /** The parts of pages that no longer stand, by block and start. */
  private partsOfReplaced(pages: readonly StoryPage[]): ReadonlyMap<string, MadePart> {
    const stays = new Set(pages.map(({ content }) => content));
    const parts = new Map<string, MadePart>();
    for (const page of this.pages)
      if (!stays.has(page.content))
        for (const made of page.parts) parts.set(startOf(made.part.placed), made);
    return parts;
  }

  /** The number of the page's first part: it goes on with a block of the page before, or is 0. */
  private firstIndex(content: PageContent, before: MadePage | undefined): number {
    const last = before?.parts.at(-1)?.part;
    const first = content.placed[0];
    return last && first && last.placed.block === first.block ? last.index + 1 : 0;
  }
}
