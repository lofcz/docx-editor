// The page filler over the boxes of today's section pass: the same lines and rules that the old
// driver placed, so the two can be compared page by page.

import type { BlockReservations } from '../../../block-reservations.ts';
import type { SectionPrepass } from '../../../section-prepass-types.ts';
import type { LayoutSession } from '../../../layout-session.ts';
import type { PageGeometry } from '../../../page-geometry.ts';
import type { SemanticLayout } from '../../../semantic-records.ts';
import type { BlockBox } from '../../../boxes/block-box.ts';
import { TableBoxes } from '../../../boxes/table-boxes.ts';
import { spaceBeside } from '../../../boxes/neighbour-spacing.ts';
import { endsFlow, type FlowToken } from '../../flow-token.ts';
import type { PageFill } from '../../page-entry.ts';
import type { BlockCursor, FlowBlock, FlowFacts, PageContent } from '../../page-filler.ts';
import { pageFiller } from '../fill-page.ts';
import type { FlowRules } from '../flow-rules.ts';

const roomOf = (reservations: BlockReservations, id: string): NonNullable<FlowBlock['room']> => ({
  top: reservations.insetOf?.(id)?.top ?? 0,
  after: reservations.extraAfter(id),
  bottom: reservations.insetOf?.(id)?.bottom ?? 0,
});

/** The body blocks of a session that laid out one section of paragraphs and tables. */
export function flowBlocks(
  session: LayoutSession,
  rules: FlowRules,
  reservations?: BlockReservations
): readonly FlowBlock[] {
  const { prepared, contentWidth } = session.prepass as SectionPrepass;
  const { paragraphs, tables } = session.boxes!;
  const tableBoxes = new TableBoxes();
  if (tables) tableBoxes.enter(tables);
  const boxes: BlockBox[] = prepared.map((entry) =>
    entry.kind === 'paragraph'
      ? paragraphs.boxOf(entry)
      : tableBoxes.boxOf(entry.table, contentWidth)
  );
  return boxes.map((box, at) => ({
    id: box.input.block,
    box,
    ...(reservations ? { room: roomOf(reservations, box.input.block) } : {}),
    space: spaceBeside(
      boxes[at - 1]?.profile.rules,
      box.profile.rules,
      boxes[at + 1]?.profile.rules,
      { spacesAddUp: rules.spacesAddUp, opensDocument: at === 0 }
    ),
    section: 'section',
    opensSection: at === 0,
    closesSection: at === boxes.length - 1,
  }));
}

/** One section with one column. The filler of plain text asks for nothing else. */
const factsOf = (width: number): FlowFacts => {
  const unread = (): never => {
    throw new Error('Plain text asks only for its section');
  };
  return {
    section: () => ({
      columns: [{ x: 0, width }],
      separator: false,
      left: 0,
      sharesSheet: false,
      balances: false,
    }),
    before: unread,
    anchorOfPositionedTable: unread,
    keepChainHoldsAnchor: unread,
    hostedTables: unread,
    sectionMarkRun: unread,
  };
};

export function cursorAt(
  blocks: readonly FlowBlock[],
  first: number,
  facts: FlowFacts
): BlockCursor {
  let current = first - 1;
  return {
    before: blocks[first - 1],
    peek: (ahead) => blocks[current + ahead],
    next: () => blocks[(current += 1)],
    facts,
  };
}

export type FilledPage = PageFill<PageContent>;

/**
 * All pages from the start, each from the end of the one before. With `alone`, every page gets
 * a copy of its token and boxes that no other page has seen, so nothing but the token can carry
 * anything over.
 */
export function fillStory(
  blocks: readonly FlowBlock[],
  rules: FlowRules,
  geometry: PageGeometry,
  alone?: () => readonly FlowBlock[]
): readonly FilledPage[] {
  const fill = pageFiller(rules);
  const at = new Map(blocks.map(({ id }, place) => [id, place]));
  const facts = factsOf(geometry.width - geometry.margin.left - geometry.margin.right);
  const pages: FilledPage[] = [];
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: offsetOf(blocks[0]!) },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    if (alone) start = structuredClone(start);
    const page = fill(start, cursorAt(alone?.() ?? blocks, at.get(start.at!.block)!, facts), {
      key: 'page',
      section: 'section',
      geometry,
      variant: 'default',
      headerBottom: 0,
      footerTop: 0,
      notesRestart: 'continuous',
    });
    pages.push(page);
    if (pages.length > blocks.length * 200) throw new Error('The filler makes no progress');
    start = page.end;
  }
  return pages;
}

const offsetOf = ({ box: { profile } }: FlowBlock): number =>
  profile.kind === 'paragraph' ? (profile.lines.offsets[0] ?? 0) : 0;

const place = (value: number): number => Math.round(value * 1000) / 1000;
/** One part of a block on a page: its block, model range, top, and space before. */
type Part = readonly [block: string, from: number, to: number, y: number, before: number];

export const filledParts = (
  pages: readonly FilledPage[],
  blocks: readonly FlowBlock[]
): Part[][] => {
  const ends = new Map(
    blocks.map(({ id, box: { profile } }) => [
      id,
      profile.kind === 'paragraph' ? profile.lines.offsets.at(-1)! : 0,
    ])
  );
  return pages.map(({ content }) =>
    content.placed.map((part) => [
      part.block,
      part.from.offset,
      part.to?.offset ?? ends.get(part.block)!,
      place(part.y),
      place(part.spaceBefore),
    ])
  );
};

export const laidParts = (layout: SemanticLayout): Part[][] =>
  layout.pages.map(({ fragments }) =>
    fragments.map((fragment) => {
      if (fragment.kind !== 'paragraph') throw new Error('Paragraphs only');
      const { paragraphId, range, box, spacing } = fragment;
      return [paragraphId, range.start, range.end, place(box.y), place(spacing.before)];
    })
  );
