// All pages of a story from the page filler, each from the end of the one before.

import { cursorAt } from '../fill/__tests__/box-source.ts';
import { pageFiller } from '../fill/fill-page.ts';
import type { FlowRules } from '../fill/flow-rules.ts';
import { endsFlow, type FlowToken } from '../flow-token.ts';
import {
  countsAfter,
  joinPageSums,
  NO_PAGES,
  sumsOfEntry,
  type PageCounts,
} from '../page-entry.ts';
import type { PageFill } from '../page-entry.ts';
import type { FlowBlock, FlowFacts, PageContent, PageEnvironment } from '../page-filler.ts';

export interface PageOfStory {
  readonly fill: PageFill<PageContent>;
  readonly section: string;
  readonly counts: PageCounts;
  readonly opens: boolean;
}

export function storyPages(
  blocks: readonly FlowBlock[],
  facts: FlowFacts,
  rules: FlowRules,
  environmentOf: (section: string, counts: PageCounts, opens: boolean) => PageEnvironment
): readonly PageOfStory[] {
  const fillPage = pageFiller(rules);
  const pages: PageOfStory[] = [];
  let sums = NO_PAGES;
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: 0 },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    const { at } = start;
    const place = at ? blocks.findIndex(({ id }) => id === at.block) : blocks.length;
    const block = blocks[place] ?? blocks[blocks.length - 1]!;
    const opens = at !== null && block.opensSection && at.offset === 0 && !at.row;
    const counts = countsAfter(sums);
    const fill = fillPage(
      start,
      cursorAt(blocks, place, facts),
      environmentOf(block.section, counts, opens)
    );
    pages.push({ fill, section: block.section, counts, opens });
    sums = joinPageSums(sums, sumsOfEntry({ ...fill, kind: 'page', dirty: false }));
    if (pages.length > blocks.length * 50 + 50) throw new Error('The filler makes no progress');
    start = fill.end;
  }
  return pages;
}
