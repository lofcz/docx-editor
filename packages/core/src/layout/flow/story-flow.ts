// One story as the page tree reads it: its blocks in order, and the pages that follow from them.
//
// A commit gives a new `FlowStory`. Blocks that did not change are the same objects, so the
// changed runs are found by comparing, and only the pages that read one of them are filled.

import { changedRun } from '../block-run.ts';
import { profileChange } from '../boxes/profile-change.ts';
import { tableContentOf } from '../boxes/table-boxes.ts';
import type { CellText } from '../boxes/table-memory.ts';
import { BlockPlaces } from './block-places.ts';
import type {
  BlockCursor,
  FillPage,
  FlowBlock,
  FlowFacts,
  PageContent,
  PlacedBox,
} from './page-filler.ts';
import type { PageEnvironment } from './page-filler.ts';
import { sameData, type FlowPlace, type FlowToken, type TableRowPlace } from './flow-token.ts';
import {
  countsAfter,
  countsAfterPage,
  NO_PAGES,
  type PageCounts,
  type PageEntry,
  type PageFill,
} from './page-entry.ts';
import { PageFlow, type FlowChange, type FlowSource } from './page-flow.ts';

export interface FlowStory {
  readonly blocks: readonly FlowBlock[];
  /** Where its blocks stand, when the maker of the story knows it. */
  readonly places?: BlockPlaces;
  readonly facts: FlowFacts;
  /** What a page has from its place: its section, its number, and whether it opens the section. */
  environmentOf(section: string, counts: PageCounts, opensSection: boolean): PageEnvironment;
  /** What the environments follow from: with the same values, they are the same. */
  readonly rooms?: readonly unknown[];
  /** The room of a page depends on the value of its number, and not only on odd or even. */
  readonly sizedByNumber?: boolean;
  /** It depends on the text of the page as well, so the environment alone does not tell it. */
  readonly sizedByText?: boolean;
}

export type StoryPage = PageEntry<PageContent>;

/** Whether a filled page is still right at its place. */
export type PageHolds = (
  section: string,
  counts: PageCounts,
  opensSection: boolean,
  content: PageContent
) => boolean;

const FIRST_PAGE = countsAfter(NO_PAGES);

const NO_CARRY = { notes: [], floats: [] } as const;

const startOf = ({ id, box: { profile } }: FlowBlock): FlowPlace => ({
  block: id,
  offset: profile.kind === 'paragraph' ? (profile.lines.offsets[0] ?? 0) : 0,
});

/** Blocks on a page before any was filled. Only the size of the scroll area depends on it. */
const BLOCKS_PER_PAGE = 25;

class StorySource implements FlowSource<PageContent> {
  readonly start: FlowToken;
  readonly places: BlockPlaces;

  constructor(
    readonly story: FlowStory,
    private readonly fillPage: FillPage,
    before?: StorySource
  ) {
    this.places = story.places ?? BlockPlaces.of(story.blocks, before?.places);
    this.start = this.tokenAt(0);
  }

  positionOf(block: string): number {
    return this.places.positionOf(block);
  }

  compare(left: FlowToken, right: FlowToken): number {
    if (!left.at || !right.at) return Number(!left.at) - Number(!right.at);
    const [a, b] = [this.positionOf(left.at.block), this.positionOf(right.at.block)];
    if (a !== b) return a - b;
    return (
      left.at.offset - right.at.offset ||
      (left.at.skipped ?? 0) - (right.at.skipped ?? 0) ||
      this.compareRows(a, left.at.row, right.at.row)
    );
  }

  tokenAt(position: number): FlowToken {
    const block = this.story.blocks[position];
    return {
      at: block ? startOf(block) : null,
      spaceAfter: 0,
      opensSection: block?.opensSection ?? false,
      ...NO_CARRY,
    };
  }

  fill(start: FlowToken, counts: PageCounts): PageFill<PageContent> {
    const { blocks, facts } = this.story;
    const at = start.at ? this.positionOf(start.at.block) : blocks.length;
    const environment = this.environmentAt(start, counts);
    return this.fillPage(start, new StoryCursor(blocks, at, facts), environment);
  }

  /** The environment of a page that starts at `start` in this version. */
  environmentAt(start: FlowToken, counts: PageCounts): PageEnvironment {
    const { section, opensSection } = this.placeOf(start);
    return this.story.environmentOf(section, counts, opensSection);
  }

  placeOf(start: FlowToken): Pick<FlowBlock, 'section' | 'opensSection'> {
    const { blocks } = this.story;
    const at = start.at ? this.positionOf(start.at.block) : blocks.length;
    // A page of carried notes or floats alone belongs to the last section.
    const block = blocks[at] ?? blocks[blocks.length - 1]!;
    const opensSection = start.at !== null && block.opensSection && isStart(start.at, block);
    return { section: block.section, opensSection };
  }

  estimate(from: FlowToken, to: FlowToken | null) {
    const place = (token: FlowToken | null): number =>
      token?.at ? this.positionOf(token.at.block) : this.story.blocks.length;
    const pages = Math.max(1, Math.ceil((place(to) - place(from)) / BLOCKS_PER_PAGE));
    const { section } = this.story.blocks[Math.min(place(from), this.story.blocks.length - 1)]!;
    const { height } = this.story.environmentOf(section, FIRST_PAGE, false).geometry;
    return { pages, height: pages * height };
  }

  /** Rows of one table in order; in one row, the place with less of its cells first. */
  private compareRows(
    at: number,
    left: TableRowPlace | undefined,
    right: TableRowPlace | undefined
  ): number {
    if (!left || !right) return Number(!!left) - Number(!!right);
    const { profile } = this.story.blocks[at]!.box;
    if (profile.kind !== 'table') return 0;
    if (left.row !== right.row) {
      const first = tableContentOf(profile).structure?.rows.find(
        ({ id }) => id === left.row || id === right.row
      );
      return first?.id === left.row ? -1 : 1;
    }
    for (const { cell, at: mine } of left.cells) {
      const other = right.cells.find((candidate) => candidate.cell === cell)?.at;
      if (!mine || !other) {
        if (!!mine !== !!other) return mine ? 1 : -1;
      } else if (mine.block === other.block && mine.offset !== other.offset)
        return mine.offset - other.offset;
      else if (mine.block !== other.block) return 1;
    }
    return left.cells.length - right.cells.length;
  }
}

const isStart = (place: FlowPlace, block: FlowBlock): boolean =>
  !place.row && !place.skipped && place.offset === startOf(block).offset;

class StoryCursor implements BlockCursor {
  readonly before: FlowBlock | undefined;
  private current: number;

  constructor(
    private readonly blocks: readonly FlowBlock[],
    first: number,
    readonly facts: FlowFacts
  ) {
    this.current = first - 1;
    this.before = blocks[first - 1];
  }

  peek(ahead: number): FlowBlock | undefined {
    return this.blocks[this.current + ahead];
  }

  next(): FlowBlock | undefined {
    return this.blocks[(this.current += 1)];
  }
}

/**
 * The runs of blocks that are not the same in the next version, in order. One edit can change
 * places far from each other: a new heading renumbers later ones, and the endnotes stand last.
 * The pages between two runs stay as they are.
 */
export function changedBlocks(
  before: readonly FlowBlock[],
  after: readonly FlowBlock[],
  places: BlockPlaces
): readonly FlowChange[] {
  const run = changedRun(before, after);
  const changes: FlowChange[] = [];
  // Up to here every block has its place in a change or between two.
  let [from, now] = [run.from, run.from];
  for (let at = run.from; at < run.before; at += 1) {
    const place = places.positionOf(before[at]!.id);
    if (place < now || after[place] !== before[at]) continue;
    if (at > from || place > now) changes.push({ from, to: at, now });
    from = at + 1;
    now = place + 1;
  }
  if (run.before > from || run.after > now) changes.push({ from, to: run.before, now });
  return changes;
}

/**
 * Whether a paragraph with other text asks the same of its pages: every line is as high as it was
 * and breaks where it did. That is a plain key. What a page can read besides the profile keeps it
 * out: lines broken for another column or beside a float, and footnotes with their own text.
 */
function asksTheSame(before: FlowBlock, after: FlowBlock): boolean {
  const [old, own] = [before.box.profile, after.box.profile];
  return (
    old.kind === 'paragraph' &&
    own.kind === 'paragraph' &&
    profileChange(old, own, after.closesSection || after.beforeRecordedBreak === true) !==
      'different' &&
    old.lines.offsets[0] === own.lines.offsets[0] &&
    own.notes.length === 0 &&
    own.anchors.length === 0 &&
    own.rules.frame === null
  );
}

/** The same for a table with other text in one cell, with what its parts are now. */
function cellTextOf(before: FlowBlock, after: FlowBlock): CellText | null {
  const [old, own] = [before.box.profile, after.box.profile];
  if (old.kind !== 'table' || own.kind !== 'table') return null;
  const { text } = tableContentOf(own).memory;
  return text && text.before === tableContentOf(old).structure ? text : null;
}

/** The page with the new text of a cell, or null when it shows the row in another way. */
function withCellText(
  content: PageContent,
  table: string,
  { row, parts }: CellText
): PageContent | null {
  const placed: PlacedBox[] = [];
  for (const part of content.placed) {
    const { rows } = part;
    const own = part.block === table && rows ? parts.get(rows) : undefined;
    if (!own && part.block === table && rows?.rows.some(({ id }) => id === row)) return null;
    placed.push(own ? { ...part, rows: own } : part);
  }
  return placed.every((part, at) => part === content.placed[at]) ? content : { ...content, placed };
}

/** Another box of the same block at the same place, between the same blocks. */
function standsAlike(before: FlowBlock, after: FlowBlock, was: FlowFacts, now: FlowFacts): boolean {
  if (before.box === after.box || before.id !== after.id) return false;
  const { columns } = now.section(after.section);
  return (
    before.section === after.section &&
    before.opensSection === after.opensSection &&
    before.closesSection === after.closesSection &&
    before.beforeRecordedBreak === after.beforeRecordedBreak &&
    sameData(before.space, after.space) &&
    sameData(before.room, after.room) &&
    sameData(was.section(before.section), now.section(after.section)) &&
    columns.every(({ width }) => width === columns[0]!.width)
  );
}

interface ListedPages {
  readonly pages: readonly StoryPage[];
  readonly counts: readonly PageCounts[];
  readonly tops: readonly number[];
}

export const sameList = (
  left: readonly unknown[],
  right: readonly unknown[] | undefined
): boolean =>
  left.length === right?.length && left.every((value, at) => Object.is(value, right[at]));

export class StoryFlow {
  private source: StorySource;
  private readonly flow: PageFlow<PageContent>;
  /** The pages were asked for their environment since the last one was filled. */
  private checked: boolean;
  /** The pages and the place of each, until the next change. */
  private listed: ListedPages | null = null;
  /** The pages for which `holdsIn` last said yes. */
  private held:
    (Pick<ListedPages, 'pages' | 'counts'> & Required<Pick<FlowStory, 'rooms'>>) | null = null;

  /** `of`: the flow of the same story to go on from. It keeps its pages. */
  constructor(
    story: FlowStory,
    private readonly fillPage: FillPage,
    of?: StoryFlow
  ) {
    this.source = of?.source ?? new StorySource(story, fillPage);
    this.flow = new PageFlow<PageContent>(this.source, of?.flow);
    this.checked = of?.checked ?? !story.sizedByNumber;
  }

  /** The same pages, for a version to go on from while this flow stays with its own. */
  copy(): StoryFlow {
    return new StoryFlow(this.source.story, this.fillPage, this);
  }

  /**
   * Go on with another version of the same story. `otherRoom`: the version gives the same place
   * another environment, so every page is asked whether its own still holds. `holds`: the same
   * question for what a page has from text elsewhere (`PageEnvironments.headersSince`).
   */
  follow(story: FlowStory, otherRoom = false, holds?: PageHolds): void {
    const { blocks: before, facts } = this.source.story;
    this.source = new StorySource(story, this.fillPage, this.source);
    this.listed = null;
    const changes = changedBlocks(before, story.blocks, this.source.places);
    this.flow.follow(this.source, changes, this.holdsWith(changes, before, facts));
    if (otherRoom) this.recheck();
    if (holds)
      this.flow.recheck(({ start, content }, counts) => {
        const { section, opensSection } = this.source.placeOf(start);
        return holds(section, counts, opensSection, content);
      });
    this.checked = !story.sizedByNumber;
  }

  /** For a change of one paragraph that asks the same as before: the pages that stay. */
  private holdsWith(
    changes: readonly FlowChange[],
    before: readonly FlowBlock[],
    facts: FlowFacts
  ): ((page: StoryPage, counts: PageCounts) => StoryPage | null) | undefined {
    const [change, another] = changes;
    if (!change || another || change.to - change.from !== 1) return undefined;
    const { story } = this.source;
    const [old, own] = [before[change.from]!, story.blocks[change.now ?? change.from]];
    if (!own || before.length !== story.blocks.length) return undefined;
    if (!standsAlike(old, own, facts, story.facts)) return undefined;
    const text = cellTextOf(old, own);
    if (!text && !asksTheSame(old, own)) return undefined;
    return (page, counts) => {
      const { start, end, content } = page;
      const stands =
        content.placed.every(
          ({ block, from, to, beside }) =>
            !beside && (text !== null || block !== own.id || (!to && isStart(from, old)))
        ) &&
        content.floats.length === 0 &&
        start.floats.length === 0 &&
        end.floats.length === 0 &&
        !this.source.environmentAt(start, counts).standing;
      if (!stands || !text) return stands ? page : null;
      const now = withCellText(content, own.id, text);
      return now && (now === content ? page : { ...page, content: now });
    };
  }

  get settled(): boolean {
    return this.checked && this.flow.settled;
  }

  /**
   * Fill one open page. Answers its index, or -1 when all pages are settled. Where numbers size
   * pages, a filled page can move the numbers after it, so the pages are asked again. The first
   * page that is asked to change has its final number, so this ends.
   */
  step(): number {
    this.listed = null;
    const at = this.flow.step();
    if (at >= 0 || this.checked) return at;
    this.checked = !this.recheck();
    return this.checked ? -1 : this.flow.step();
  }

  /** Whether every page keeps its room when the story is `story`, with the same blocks. */
  holdsIn(story: FlowStory): boolean {
    const { pages, counts } = this.list();
    const last = this.held && sameList(this.held.rooms, story.rooms) ? this.held : null;
    // Pages of a section differ by the side of their number and of their sheet, and by the number
    // itself only where it sizes a header. One of each kind answers for the others.
    const keys = new Map<string, string>();
    const holds = pages.every((page, at) => {
      if (last?.pages[at] === page && last.counts[at]!.number === counts[at]!.number) return true;
      const { start, environment } = page;
      const { section, opensSection } = this.source.placeOf(start);
      const { index, number } = counts[at]!;
      const kind = `${opensSection} ${index % 2} ${story.sizedByNumber ? number : number % 2} ${section}`;
      let key = keys.get(kind);
      if (key === undefined)
        keys.set(kind, (key = story.environmentOf(section, counts[at]!, opensSection).key));
      return key === environment;
    });
    this.held = holds && story.rooms ? { pages, counts, rooms: story.rooms } : null;
    return holds;
  }

  private recheck(): boolean {
    return this.flow.recheck(
      ({ start, environment }, counts) =>
        this.source.environmentAt(start, counts).key === environment
    );
  }

  /** The pages in order, up to the first gap. */
  pages(): readonly StoryPage[] {
    return this.list().pages;
  }

  /** Pages of this version and of the one before that no page has replaced yet. */
  get size(): number {
    return this.flow.entries.summary.pages;
  }

  /**
   * About how many pages follow those that stand. A new stretch holds as many blocks on a page as
   * they do: long paragraphs take more pages than its first estimate says.
   */
  get open(): number {
    const { ready } = this;
    const known = this.size - ready;
    const end = this.pageAt(ready - 1)?.end.at;
    const placed = end ? this.positionOf(end.block) : 0;
    if (placed <= 0) return known;
    return Math.max(known, Math.round(((this.blocks.length - placed) * ready) / placed));
  }

  /** How many of the first pages stand, while others are still to be filled. */
  get ready(): number {
    const open = this.flow.frontier();
    return open < 0 ? this.flow.entries.size : open;
  }

  /** One page, without the list of all of them. */
  pageAt(index: number): StoryPage | undefined {
    const entry = this.flow.entries.get(index);
    return entry?.kind === 'page' ? entry : undefined;
  }

  /** What the pages before a page say about its place. */
  countsAt(index: number): PageCounts {
    return this.listed?.counts[index] ?? countsAfter(this.flow.entries.before(index));
  }

  /** The heights of the sheets above a page, added up. */
  heightBefore(index: number): number {
    return this.listed?.tops[index] ?? this.flow.entries.before(index).height;
  }

  private list(): ListedPages {
    if (this.listed) return this.listed;
    const pages: StoryPage[] = [];
    const counts: PageCounts[] = [];
    const tops: number[] = [];
    let [place, top] = [FIRST_PAGE, 0];
    for (const entry of this.flow.entries.iterate()) {
      if (entry.kind === 'gap') break;
      pages.push(entry);
      counts.push(place);
      tops.push(top);
      place = countsAfterPage(entry, place);
      top += entry.height;
    }
    this.listed = { pages, counts, tops };
    return this.listed;
  }

  get blocks(): readonly FlowBlock[] {
    return this.source.story.blocks;
  }

  /** Whether a page that starts there is the first one of its section. */
  opensSection({ at }: FlowToken): boolean {
    const block = at && this.blockAt(this.positionOf(at.block));
    return !!block && block.opensSection && isStart(at, block);
  }

  blockAt(position: number): FlowBlock | undefined {
    return this.source.story.blocks[position];
  }

  positionOf(block: string): number {
    return this.source.positionOf(block);
  }
}
