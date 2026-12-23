// The records of today's pages, made from the pages of the flow.
//
// A page that was not filled again keeps its record, and a part that stands where it stood keeps
// its fragment, so paint and caret see only what changed.

import type { BlockFragmentRecord, PageRecord } from '../../semantic-records.ts';
import type { FlowBlock, PageContent, PlacedBox } from '../page-filler.ts';
import type { StoryFlow, StoryPage } from '../story-flow.ts';

/** What a fragment shows of the blocks beside it. */
export interface PartNeighbours {
  readonly continuesAbove: boolean;
  readonly continuesBelow: boolean;
  readonly fillContinuesAbove: boolean;
  readonly fillContinuesBelow: boolean;
}

export interface PlacedPart {
  readonly block: FlowBlock;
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
  fragment(part: PlacedPart): BlockFragmentRecord;
  /** The record of a page with its fragments. */
  page(index: number, fragments: readonly BlockFragmentRecord[], content: PageContent): PageRecord;
}

interface MadePart {
  readonly part: PlacedPart;
  readonly fragment: BlockFragmentRecord;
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

function samePlaced(left: PlacedBox, right: PlacedBox): boolean {
  if (left === right) return true;
  // A split row and lines beside a float belong to the page that made them.
  if (left.from.row || right.from.row || left.to?.row || right.to?.row) return false;
  return (
    left.beside === right.beside &&
    left.y === right.y &&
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

const samePart = (left: PlacedPart, right: PlacedPart): boolean =>
  left.block === right.block &&
  left.index === right.index &&
  left.opensPage === right.opensPage &&
  samePlaced(left.placed, right.placed) &&
  sameNeighbours(left.neighbours, right.neighbours);

export class PageRecords {
  private pages: readonly MadePage[] = [];

  /** Of the last update: pages with the record they had, and fragments that were made. */
  kept = 0;
  made = 0;

  /** The records of all pages of `flow`, in order. Without `sameShell` every page is new. */
  update(flow: StoryFlow, source: RecordSource, sameShell: boolean): readonly PageRecord[] {
    const pages = flow.pages();
    const before = new Map(this.pages.map((page) => [page.content, page]));
    const known = this.partsOfReplaced(pages);
    const made: MadePage[] = [];
    this.kept = 0;
    this.made = 0;
    for (const [index, { content }] of pages.entries()) {
      const first = this.firstIndex(content, made[index - 1]);
      const old = before.get(content);
      const stands =
        sameShell &&
        old !== undefined &&
        old.record.index === index &&
        (old.parts[0]?.part.index ?? 0) === first &&
        old.parts.every(({ part }) => {
          const position = flow.positionOf(part.placed.block);
          return (
            flow.blockAt(position) === part.block &&
            sameNeighbours(source.neighboursOf(position), part.neighbours)
          );
        });
      if (stands) {
        this.kept += 1;
        made.push(old);
        continue;
      }
      const parts = content.placed.map((placed, at): MadePart => {
        const position = flow.positionOf(placed.block);
        const part: PlacedPart = {
          block: flow.blockAt(position)!,
          placed,
          index: at === 0 ? first : 0,
          neighbours: source.neighboursOf(position),
          page: index,
          opensPage: at === 0,
        };
        const same = old?.parts[at] ?? known.get(`${placed.block} ${placed.from.offset}`);
        if (same && samePart(same.part, part)) return { part, fragment: same.fragment };
        this.made += 1;
        return { part, fragment: source.fragment(part) };
      });
      const fragments = parts.map(({ fragment }) => fragment);
      const drawings = content.floats.flatMap(({ record }) => (record ? [record] : []));
      const page = source.page(index, fragments, content);
      const record = drawings.length > 0 ? { ...page, anchoredDrawings: drawings } : page;
      made.push({ content, parts, record });
    }
    this.pages = made;
    return made.map(({ record }) => record);
  }

  /** The parts of pages that no longer stand, by block and start. */
  private partsOfReplaced(pages: readonly StoryPage[]): ReadonlyMap<string, MadePart> {
    const stays = new Set(pages.map(({ content }) => content));
    const parts = new Map<string, MadePart>();
    for (const page of this.pages)
      if (!stays.has(page.content))
        for (const made of page.parts)
          parts.set(`${made.part.placed.block} ${made.part.placed.from.offset}`, made);
    return parts;
  }

  /** The number of the page's first part: it goes on with a block of the page before, or is 0. */
  private firstIndex(content: PageContent, before: MadePage | undefined): number {
    const last = before?.parts.at(-1)?.part;
    const first = content.placed[0];
    return last && first && last.placed.block === first.block ? last.index + 1 : 0;
  }
}
