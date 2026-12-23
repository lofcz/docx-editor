// The pages of a whole story: every section, its headers and notes, in one page tree.
//
// This is the way from the prepared sections to the published records. Each section brings its
// blocks, the page filler decides where pages end, and the records are made from the placed
// parts. Nothing is laid out twice, and nothing depends on an earlier result but by reuse.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { paragraphFragment } from '../boxes/paragraph-fragment.ts';
import { fillGroupJoins } from '../cell-border-groups.ts';
import { changedRun, comparedRun, shortestRun, withRun, type BlockRun } from '../block-run.ts';
import { bodyAnchorFrameBase } from '../body-flow-helpers.ts';
import { clipInlineDrawingToBodyBand, columnPaperClip, pageClipRegion } from '../drawing-layout.ts';
import { sortDrawingsForPaint } from '../drawing-exclusion.ts';
import { summarizeFlushedPage } from '../field-projection.ts';
import { remapPage } from '../hf-layout.ts';
import type { NoteMarks } from '../note-mark-projection.ts';
import { blocksWithNoteMarks } from '../note-mark-projection.ts';
import { pageBordersFingerprint } from '../page-borders.ts';
import type { PageFurniture } from '../page-furniture-insets.ts';
import { paritySheetAt } from '../page-parity-sheet.ts';
import { copyWithProof } from '../table-budget-proof.ts';
import { columnSeparatorBoxes, resolveSectionColumns } from '../section-columns.ts';
import { SHEET_GUTTER_PT } from '../section-page-furniture.ts';
import { LARGE_TABLE_CHILDREN } from '../semantic-table.ts';
import type { PreparedBlock } from '../section-prepass-types.ts';
import type { BlockFragmentRecord, LayoutBox, PageRecord } from '../semantic-records.ts';
import type { ParagraphBox } from '../boxes/paragraph-boxes.ts';
import { tableContentOf } from '../boxes/table-boxes.ts';
import type { PreparedParagraph } from '../boxes/paragraph-lines.ts';
import { sectionFlow } from './fill/columns/section-flow.ts';
import { pageFiller } from './fill/fill-page.ts';
import { collapses, staysBelowBreak } from './fill/section-mark.ts';
import { floatLayouts, type PositionedTables } from './fill/floats/float-layout.ts';
import { anchorFlow } from '../table-float-exclusion.ts';
import type { FlowRules } from './fill/flow-rules.ts';
import { EndNotes, endNoteSection, isEndNoteRun, type EndNoteRun } from './end-notes.ts';
import { BlockPlaces } from './block-places.ts';
import { FlowBlocks, type PreparedSection } from './flow-blocks.ts';
import { Footnotes } from './footnotes.ts';
import type { NotesPage, NoteStories } from './note-stories.ts';
import { PageCountFlow } from './page-count-flow.ts';
import { isPlainBox } from './plain-block.ts';
import type { PageCounts } from './page-entry.ts';
import {
  environmentOf,
  PageEnvironments,
  type PageFields,
  type PageSection,
} from './page-environment.ts';
import type {
  FlowBlock,
  FlowFacts,
  PageContent,
  PageEnvironment,
  SectionFlow as SectionFacts,
} from './page-filler.ts';
import type { PageNoteMarks } from './page-note-marks.ts';
import type { RunningHeaders, RunningStory } from './running-headers.ts';
import {
  sameList,
  StoryFlow,
  type FlowStory,
  type PageHolds,
  type StoryPage,
} from './story-flow.ts';
import {
  PageRecords,
  type PartNeighbours,
  type PlacedPart,
  type RecordSource,
} from './view/page-records.ts';
import { withFrames } from './view/frame-parts.ts';
import { movedParagraph } from './view/moved-paragraph.ts';
import { partLines } from './view/part-lines.ts';

export interface DocumentSection extends PreparedSection {
  readonly page: PageSection;
  /** Its place among the sections of the document. */
  readonly number: number;
  /** `sectionMarksJoiningBreakSheet` and `endnotesFollowTable`, for the mark that ends it. */
  readonly markJoinsBreak: boolean;
  readonly endnotesFollowTable: boolean;
  /** Something in the section takes room from other text, or its columns have other widths. */
  readonly floats: boolean;
  /** A block of the section for a column of another width than its first, or out of its frame. */
  prepare(block: PreparedBlock, width: number, unframed?: boolean): PreparedBlock;
}

export interface FlowDocument {
  readonly sections: readonly DocumentSection[];
  readonly rules: FlowRules;
  readonly facingPages: boolean;
  readonly noColumnBalance: boolean;
  readonly notes: {
    readonly stories: NoteStories;
    /** Notes that stand together at the end of a section or of the document. */
    readonly runs: readonly EndNoteRun[];
    /** Set when a section restarts its note numbers on every page. */
    readonly onPage: PageNoteMarks | null;
  } | null;
  /** Set when a header shows text of its page. */
  readonly running: RunningHeaders | null;
}

const identities = new WeakMap<object, number>();
let lastIdentity = 0;
/** A number that names an object for as long as it lives. */
function identityOf(object: object): number {
  let own = identities.get(object);
  if (own === undefined) identities.set(object, (own = lastIdentity += 1));
  return own;
}
const storiesOf = (furniture: PageFurniture | undefined): string =>
  furniture
    ? [furniture.headers, furniture.footers]
        .map((stories) =>
          [...stories].map(([variant, story]) => `${variant}${identityOf(story)}`).join()
        )
        .join('/')
    : '';

const at = (section: PageSection, firstOfSection: boolean, number: number) =>
  environmentOf({ section, number, firstOfSection });

const heightIn = ({ geometry, headerBottom, footerTop }: PageEnvironment): number => {
  const { top, bottom } = geometry.margin;
  return Math.max(1, geometry.height - top - bottom - headerBottom - footerTop);
};

/** One version of the story, with everything that its pages ask for. */
class Version {
  readonly blocks: readonly FlowBlock[];
  readonly environments: PageEnvironments;
  readonly facts: FlowFacts;
  readonly footnotes: Footnotes | null;
  readonly runs: ReadonlyMap<string, EndNoteRun>;
  /** The story as headers with text of their page read it. */
  readonly story: RunningStory;
  private roomNames: string | null = null;
  readonly places: BlockPlaces;
  private readonly numbers: ReadonlyMap<string, number>;
  /** The place of each section's first block in the story. */
  private readonly starts: readonly number[];
  private readonly flows = new Map<string, SectionFacts>();
  private readonly positioned = new Map<DocumentSection, PositionedTables>();

  constructor(
    readonly input: FlowDocument,
    parts: ReadonlyMap<string, FlowBlocks>,
    readonly endNotes: EndNotes | null,
    changedNotes: ReadonlySet<string>,
    before: Version | null
  ) {
    const { sections, notes, rules, facingPages, running } = input;
    this.numbers = new Map(sections.map(({ page }, number) => [page.id, number]));
    this.runs = new Map(notes?.runs.map((run) => [run.id, run]));
    this.footnotes = notes && new Footnotes(notes.stories, notes.runs);
    const lists: (readonly FlowBlock[])[] = [];
    const starts: number[] = [];
    let count = 0;
    const add = (more: readonly FlowBlock[]): void => {
      lists.push(more);
      count += more.length;
    };
    for (const section of sections) {
      const { id, properties } = section.page;
      starts.push(count);
      const facts = JSON.stringify([
        this.sectionFacts(id),
        properties.breakType,
        properties.pageNumbering?.start,
      ]);
      const pageHeight = this.notesPage(id).height;
      const { spacesAddUp } = rules;
      const own = parts.get(id)!.update(section, facts, { spacesAddUp, pageHeight, changedNotes });
      add(own.length > 0 ? own : [parts.get(id)!.empty(section.column.width)]);
      for (const run of notes?.runs ?? [])
        if (run.after === id) add(endNotes!.blocksOf(run, this.notesPage(id)));
    }
    const [first = [], ...others] = lists;
    const blocks = others.length > 0 ? first.concat(...others) : first;
    this.blocks = blocks;
    this.starts = starts;
    this.places = BlockPlaces.of(blocks, before?.places);
    const listItems = sections[0]?.listItems;
    this.story = {
      blockAt: (position) => blocks[position],
      positionOf: (block) => this.places.positionOf(block),
      ...(listItems ? { listItems } : {}),
    };
    this.environments = new PageEnvironments(
      new Map(sections.map(({ page }) => [page.id, page])),
      new Map(
        [...this.runs].map(([id, { after }]) => [
          id,
          { after, top: endNotes!.topOf(this.notesPage(after)) },
        ])
      ),
      facingPages,
      running && { headers: running, story: this.story }
    );
    this.facts = this.factsOf();
  }

  /** Whether the pages have around their text what they had in `before`. */
  hasRoomsOf(before: Version): boolean {
    return (
      sameList(before.environments.rooms, this.environments.rooms) || before.rooms === this.rooms
    );
  }

  private get rooms(): string {
    return (this.roomNames ??= JSON.stringify(
      this.input.sections.map(({ page }) =>
        [1, 2].flatMap((number) => [true, false].map((first) => at(page, first, number).key))
      )
    ));
  }

  private factsOf(): FlowFacts {
    const { footnotes, blocks, input } = this;
    const section = (id: string): SectionFacts => this.sectionFacts(id);
    const facts: Partial<FlowFacts> = {
      section,
      ...(footnotes
        ? {
            footnotes: (environment: PageEnvironment, height: number) =>
              footnotes.on({ ...this.notesPage(environment.section), height }),
          }
        : {}),
      ...(input.sections.some(({ floats }) => floats)
        ? {
            floats: floatLayouts({
              context: input.sections[0]!.context,
              positionOf: this.story.positionOf,
              preparedAt: (position) => this.preparedAt(position),
              prepare: (position, width) => {
                const entry = this.preparedAt(position);
                if (entry?.kind !== 'paragraph') return undefined;
                return this.within(position).section.prepare(entry, width) as PreparedParagraph;
              },
              prepareUnframed: (position, width) => {
                const entry = this.preparedAt(position);
                if (entry?.kind !== 'paragraph') return undefined;
                const { section: own } = this.within(position);
                return own.prepare(entry, width, true) as PreparedParagraph;
              },
              spaceAt: (position) => blocks[position]!.space,
              boxAt: (position) => blocks[position]?.box,
              positionedTables: (position) => this.positionedTablesOf(position),
              tableDeps: (position) => this.within(position).section.tables,
              sectionAt: (position) => blocks[position]!.section,
              facts: { section },
              standingOn: ({ standing }) => standing ?? [],
            }),
          }
        : {}),
    };
    return facts as FlowFacts;
  }

  /** The positioned tables of the section that holds a place, by their places in the story. */
  private positionedTablesOf(position: number): PositionedTables {
    const { section, at: own } = this.within(position);
    let known = this.positioned.get(section);
    if (!known) {
      const { prepared, column, context } = section;
      const { positionedTables, positionedTablePolicy } = anchorFlow(
        prepared,
        column.width,
        context.styleCascade,
        context.displayMode,
        context.authorFilter,
        context.options.compatibilityMode
      );
      const first = position - own;
      const anchors = positionedTables.map((anchor) => ({
        ...anchor,
        sourceIndex: first + anchor.sourceIndex,
      }));
      this.positioned.set(section, (known = { anchors, breaks: positionedTablePolicy }));
    }
    return known;
  }

  /** The section of an id; for a run of endnotes, the one whose sheets it goes on. */
  sectionOf(id: string): DocumentSection {
    return this.input.sections[this.numberOf(id)]!;
  }

  numberOf(id: string): number {
    return this.numbers.get(this.runs.get(id)?.after ?? id)!;
  }

  /** The section that holds the block at a place of the story, and its place there. */
  within(position: number): { readonly section: DocumentSection; readonly at: number } {
    let [low, high] = [0, this.starts.length - 1];
    while (low < high) {
      const middle = (low + high + 1) >> 1;
      if (this.starts[middle]! <= position) low = middle;
      else high = middle - 1;
    }
    return { section: this.input.sections[low]!, at: position - this.starts[low]! };
  }

  preparedAt(position: number): PreparedBlock | undefined {
    if (position < 0 || position >= this.blocks.length) return undefined;
    const { section, at: own } = this.within(position);
    return section.prepared[own];
  }

  sectionFacts(id: string): SectionFacts {
    let facts = this.flows.get(id);
    if (!facts) {
      const { sections, noColumnBalance } = this.input;
      const number = this.numberOf(id);
      const { page, markJoinsBreak, endnotesFollowTable } = sections[number]!;
      const { left, right } = page.geometry.margin;
      facts = this.runs.has(id)
        ? endNoteSection(page.geometry.width - left - right, left)
        : sectionFlow(page, sections[number - 1]?.page, sections[number + 1]?.page, {
            noColumnBalance,
            markJoinsBreak,
            endnotesFollowTable,
          });
      this.flows.set(id, facts);
    }
    return facts;
  }

  /** Whether the block at a place is a section mark that takes no room. */
  collapses(position: number): boolean {
    const [above, block] = [this.blocks[position - 1], this.blocks[position]];
    if (!block?.closesSection) return false;
    const facts = this.sectionFacts(block.section);
    return (
      staysBelowBreak(block, above, facts) || collapses(block, above, facts, this.input.rules)
    );
  }

  notesPage(id: string): NotesPage {
    const { page, number } = this.sectionOf(id);
    const { width, margin } = page.geometry;
    return {
      height: heightIn(at(page, false, 1)),
      width: width - margin.left - margin.right,
      section: number,
      oneColumn: page.properties.columns.count === 1,
    };
  }
}

const NO_NEIGHBOURS: PartNeighbours = {
  continuesAbove: false,
  continuesBelow: false,
  fillContinuesAbove: false,
  fillContinuesBelow: false,
};
const NO_CHANGE: ReadonlySet<string> = new Set();
const NO_MARKS: NoteMarks = new Map();

/** A page as published, and what it was made of beside its own text. */
interface PublishedPage {
  readonly key: readonly unknown[];
  readonly record: PageRecord;
}

/** How many pages the document has, and each of its sections. */
interface PageCount {
  readonly count: number;
  readonly sizes: ReadonlyMap<number, number>;
  /** The pages that were counted, and the sections that they were counted for. */
  readonly entries: readonly StoryPage[];
  readonly sections: readonly DocumentSection[];
}

/** What was published last, each list by the index of the page. */
interface PublishedPages {
  readonly pages: readonly PageRecord[];
  readonly entries: readonly StoryPage[];
  readonly shown: readonly PageRecord[];
  /** The top of each sheet, and the number that the pages before it give it. */
  readonly tops: readonly number[];
  readonly numbers: readonly number[];
  /** Pages at which a list goes on with what an earlier version had. */
  readonly seams: readonly number[];
  readonly sections: readonly DocumentSection[];
  readonly count: PageCount;
  readonly stories: NoteStories | undefined;
}

const samePages = (
  left: readonly DocumentSection[] | undefined,
  right: readonly DocumentSection[]
): boolean =>
  left?.length === right.length && left.every(({ page }, at) => page === right[at]!.page);

const sameCount = (left: PageCount, right: PageCount): boolean =>
  left === right ||
  (left.count === right.count &&
    left.sizes.size === right.sizes.size &&
    [...left.sizes].every(([section, size]) => right.sizes.get(section) === size));

/** Where two versions of a document differ, for each section. */
export type DocumentRuns = readonly BlockRun[];

export class DocumentFlow {
  private parts = new Map<string, FlowBlocks>();
  private version: Version | null = null;
  private endNotes: { readonly stories: NoteStories; readonly notes: EndNotes } | null = null;
  private flow: StoryFlow | PageCountFlow | null = null;
  private rules = '';
  private shell = '';
  private records = new PageRecords();
  private last: PublishedPages | null = null;
  /** Of the last version whose pages all stood. */
  private counted: PageCount | null = null;
  private countedAll = false;
  private readonly published = new WeakMap<PageRecord, PublishedPage>();
  /** Pages that the last version filled. */
  filled = 0;

  /** The same pages, for a version to go on from while this flow stays with its own. */
  copy(): DocumentFlow {
    const copy = new DocumentFlow();
    copy.parts = new Map([...this.parts].map(([id, part]) => [id, part.copy()]));
    copy.version = this.version;
    copy.endNotes = this.endNotes;
    copy.flow = this.flow?.copy() ?? null;
    copy.rules = this.rules;
    copy.shell = this.shell;
    copy.records = this.records.copy();
    copy.last = this.last;
    copy.counted = this.counted;
    copy.countedAll = this.countedAll;
    return copy;
  }

  /**
   * The run of blocks in each section that is not the same in `input`, or null with other sections.
   * The version that `input` was made from knows it. For another one `within` holds every
   * difference, and is null where that is not known.
   */
  changesTo({ sections }: FlowDocument, within?: DocumentRuns | null): DocumentRuns | null {
    const own = this.version?.input.sections;
    if (own?.length !== sections.length) return null;
    return sections.map(({ prepared }, at) => {
      const before = own[at]!.prepared;
      if (within === undefined) return changedRun(before, prepared);
      return within ? shortestRun(before, prepared, within[at]!) : comparedRun(before, prepared);
    });
  }

  /** Go on in place of `last`, another version of the same document. */
  takeOver(last: DocumentFlow): void {
    this.records.takeOver(last.records);
  }

  /** Of the last `pages()`: pages with the text they had, and parts that were made. */
  get kept(): number {
    return this.records.kept;
  }
  get made(): number {
    return this.records.made;
  }
  get blocks(): number {
    return this.version?.blocks.length ?? 0;
  }

  private get shown(): StoryFlow {
    return this.flow instanceof PageCountFlow ? this.flow.shown : this.flow!;
  }

  /** The names in the break cache of the lines in the cells of all tables. */
  *cellBreakKeys(): Iterable<string> {
    for (const part of this.parts.values()) yield* part.cellBreakKeys();
  }

  /** Goes on with another version of the document. Its pages follow with `step`. */
  follow(input: FlowDocument): void {
    const { running, sections } = input;
    const rules = JSON.stringify([
      input.rules,
      input.facingPages,
      input.noColumnBalance,
      // Other headers with text of their page: the pages are asked anew what room they leave.
      running && sections.map(({ page }) => storiesOf(page.furniture)),
    ]);
    const parts = new Map<string, FlowBlocks>();
    input.sections.forEach(({ page: { id } }, number) => {
      parts.set(id, this.parts.get(id) ?? new FlowBlocks(id, number === 0));
    });
    this.parts = parts;
    const stories = input.notes?.stories;
    const known = this.endNotes?.stories;
    const changedNotes =
      stories && known && stories !== known ? stories.changedSince(known) : NO_CHANGE;
    if (stories !== known)
      this.endNotes = stories ? { stories, notes: new EndNotes(stories) } : null;
    const before = this.version;
    const version: Version = new Version(
      input,
      parts,
      this.endNotes?.notes ?? null,
      changedNotes,
      before
    );
    const otherRooms = !before || !version.hasRoomsOf(before);
    const goesOn = this.flow !== null && this.rules === rules;
    this.version = version;
    this.rules = rules;
    this.filled = 0;
    this.records.made = 0;
    const { environments } = version;
    const storyWith = (own: PageEnvironments): FlowStory => ({
      blocks: version.blocks,
      places: version.places,
      facts: version.facts,
      environmentOf: (section, counts, opens) => own.of(section, counts, opens),
      rooms: own.rooms,
      sizedByNumber: environments.sizedByNumber,
      sizedByText: running !== null,
    });
    /** Whether a page keeps the room of its header, when only text of the document changed. */
    const headersHold = (count?: number): PageHolds | undefined => {
      if (!before) return undefined;
      const { from, before: was, after } = changedRun(before.blocks, version.blocks);
      const [old, now] = [before.environments, environments].map((own) =>
        count === undefined ? own : own.counted(count)
      ) as [PageEnvironments, PageEnvironments];
      return now.headersSince(
        old,
        before.blocks.slice(from, was),
        version.blocks.slice(from, after)
      );
    };
    if (environments.sizedByCount) {
      const counted = (count: number | undefined): FlowStory =>
        storyWith(count === undefined ? environments : environments.counted(count));
      if (goesOn && !otherRooms && this.flow instanceof PageCountFlow)
        this.flow.follow(counted, headersHold);
      else this.flow = new PageCountFlow(counted, pageFiller(input.rules));
    } else if (goesOn && this.flow instanceof StoryFlow)
      this.flow.follow(storyWith(environments), otherRooms, headersHold());
    else this.flow = new StoryFlow(storyWith(environments), pageFiller(input.rules));
  }

  /** Fill one page. False when all pages stand. */
  step(): boolean {
    if (this.flow!.step() < 0) return false;
    this.filled += 1;
    return true;
  }

  /** Every page stands. */
  get settled(): boolean {
    return this.flow!.settled;
  }

  /** Pages from the first on that stand already, while later ones are still to be filled. */
  get ready(): number {
    // The headers of the pages can still get the room of another page count.
    return this.flow instanceof StoryFlow ? this.flow.ready : 0;
  }

  /** The last page that stands ends between the rows of a table that is long to lay out. */
  get endsInLongTable(): boolean {
    const flow = this.shown;
    const place = flow.pageAt(this.ready - 1)?.end.at;
    const profile = place?.row && flow.blockAt(flow.positionOf(place.block))?.box.profile;
    if (!profile || profile.kind !== 'table') return false;
    return (tableContentOf(profile).structure?.rows.length ?? 0) >= LARGE_TABLE_CHILDREN;
  }

  /** About how many pages are still to be filled. */
  get open(): number {
    return this.shown.open;
  }

  /** The records of the first `count` pages, or of all of them. */
  pages(count = Infinity): readonly PageRecord[] {
    const { sections } = this.version!.input;
    const shell = JSON.stringify(
      sections.map(({ page: { geometry, properties } }) => [
        geometry,
        properties.pageBorders && pageBordersFingerprint(properties.pageBorders),
      ])
    );
    const source = new Source(this.version!, this.shown, this.environments);
    const pages = this.records.update(this.shown, source, this.shell === shell, count);
    this.shell = shell;
    return this.publish(pages, source);
  }

  /** Whether a header can show text of one of these paragraphs (`STYLEREF`). */
  headersRead(paragraphs: readonly OoxmlElement[]): boolean {
    return this.version?.input.running?.read(paragraphs) ?? false;
  }

  /** The section that a page starts in, and the first page that holds a part of it. */
  sectionOfPage(index: number): { readonly sectionIndex: number; readonly sectionStart: number } {
    const version = this.version!;
    const entries = this.shown.pages();
    const at = Math.max(0, Math.min(index, entries.length - 1));
    const source = new Source(version, this.shown, this.environments);
    const sectionIndex = version.numberOf(source.startOf(at).section);
    let sectionStart = at;
    for (let page = at; page >= 0; page -= 1) {
      const { regions } = entries[page]!.content;
      if (regions.some(({ section }) => version.numberOf(section) === sectionIndex))
        sectionStart = page;
      else if (regions.length > 0 && sectionStart < at) break;
    }
    return { sectionIndex, sectionStart };
  }

  /** Where the first column of a block's section stands on a page; undefined when it is not there. */
  columnLeft(page: number, block: string): number | undefined {
    const { blocks, places } = this.version!;
    const section = blocks[places.positionOf(block)]?.section;
    const entry = this.shown.pages()[page];
    for (const region of entry?.content.regions ?? [])
      if (region.section === section) return region.columns[0]?.x;
    return undefined;
  }

  private get environments(): PageEnvironments {
    const { environments } = this.version!;
    const count = this.flow instanceof PageCountFlow ? this.flow.pageCount : undefined;
    return count === undefined ? environments : environments.counted(count);
  }

  /** The pages at their place on the stack of sheets, with their headers, footers and notes. */
  private publish(pages: readonly PageRecord[], source: Source): readonly PageRecord[] {
    const { input } = this.version!;
    const flow = this.shown;
    const entries = flow.pages();
    const { sections } = input;
    const { last } = this;
    // While pages are open the document keeps the count it had. The open ones are not all here,
    // and pages that stay as they are would show another count for a moment. A document that
    // opens had none: it counts the pages that stand.
    if (this.settled || !this.counted || !this.countedAll) this.counted = this.countPages(entries);
    this.countedAll ||= this.settled;
    const { count, sizes } = this.counted;
    const { onPage, stories } = input.notes ?? {};
    // Marks and texts from the pages before can change on a page that did not.
    const keeps =
      last !== null &&
      samePages(last.sections, sections) &&
      !input.running &&
      !onPage &&
      last.stories === stories &&
      sameCount(last.count, this.counted);
    const end = pages.length;
    const shown = last?.shown.slice(0, keeps ? undefined : end) ?? [];
    const tops = last?.tops.slice(0, keeps ? undefined : end) ?? [];
    const numbers = last?.numbers.slice(0, keeps ? undefined : end) ?? [];
    let marks = NO_MARKS;
    /** The number that each reference got on the last page that shows it, when numbers restart. */
    const marked = new Map<string, string | null>();
    let changed = last?.shown.length !== end;
    /** The place and the number of the page before were those of the last time. */
    let inStep = true;
    for (let index = 0; index < end; index += 1) {
      const page = pages[index]!;
      if (last?.seams.includes(index)) inStep = false;
      if (keeps && page === last.pages[index] && entries[index] === last.entries[index]) {
        // The same pages in a row follow each other as they did, so one of them answers for all.
        inStep ||=
          last.tops[index] === flow.heightBefore(index) + index * SHEET_GUTTER_PT &&
          last.numbers[index] === flow.countsAt(index).number;
        if (inStep) continue;
      }
      inStep = false;
      const { content, restart } = entries[index]!;
      const y = flow.heightBefore(index) + index * SHEET_GUTTER_PT;
      const { number } = flow.countsAt(index);
      tops[index] = y;
      numbers[index] = number;
      const { section, opens } = source.startOf(index);
      const own = this.version!.sectionOf(section).page;
      const show = (record: PageRecord): void => {
        changed ||= record !== shown[index];
        shown[index] = record;
      };
      if (page.parityBlank) {
        const stood = last?.shown[index];
        show(paritySheetAt(index, y, own.geometry, stood?.parityBlank ? stood : undefined));
        continue;
      }
      const pageNumber = restart ?? number;
      const format = own.properties.pageNumbering?.fmt;
      const fieldSource = {
        pageNumber,
        sectionPageCount: sizes.get(this.version!.numberOf(section)) ?? 1,
        ...(format ? { format } : {}),
      };
      if (onPage) {
        const notes = content.notes?.pieces.map(({ scope }) => scope) ?? [];
        marks = onPage.on(page.fragments, notes, marked);
        for (const [note, mark] of marks) marked.set(note, mark);
      }
      const values = input.running && source.running(content);
      const key: readonly unknown[] = [
        index,
        y,
        pageNumber,
        fieldSource.sectionPageCount,
        format,
        opens,
        // The same object while the section says the same (`sameSection`).
        own,
        source.countsPages(own.furniture) ? count : 0,
        values && JSON.stringify([...values]),
        onPage && JSON.stringify([...marks]),
        stories,
      ];
      const known = this.published.get(page);
      if (known && known.key.every((value, part) => value === key[part])) {
        show(known.record);
        continue;
      }
      // Other text at the same place leaves the header, the footer and the numbers as they are.
      const before = last && this.published.get(last.pages[index]!);
      const stands = before?.key.every((value, part) => value === key[part]) && before.record;
      const fields = { ...fieldSource, pageCount: count, sheetNumber: index + 1 };
      const sheet = stands ? null : source.sheetAt(index, content, fields);
      const record = remapPage(
        source.surround({ ...page, ...sheet }, index, content, marks),
        index,
        y
      );
      const numbered = {
        ...record,
        ...(stands && stands.header ? { header: stands.header } : {}),
        ...(stands && stands.footer ? { footer: stands.footer } : {}),
        pageFieldSource: stands ? stands.pageFieldSource! : fieldSource,
      };
      this.published.set(page, { key, record: numbered });
      show(numbered);
    }
    // Pages after the first ones of a pass keep what they had, for the rest of that pass.
    const rest = keeps && last.shown.length > end;
    this.last = {
      pages: rest ? withRun(last.pages, 0, end, pages) : pages,
      entries: rest ? withRun(last.entries, 0, end, entries.slice(0, end)) : entries,
      shown: changed ? shown : last!.shown,
      tops,
      numbers,
      seams: rest ? [end, ...last.seams.filter((seam) => seam > end)] : [],
      sections,
      count: this.counted,
      stories,
    };
    return rest ? shown.slice(0, end) : this.last.shown;
  }

  /** The endnotes after a section stand on its sheets, so those pages count for it. */
  private countPages(entries: readonly StoryPage[]): PageCount {
    const { sections, notes } = this.version!.input;
    // The count goes on from an earlier version while its pages name the same sections.
    const known = !notes && samePages(this.counted?.sections, sections) ? this.counted : null;
    const before = known?.entries ?? [];
    const sizes = new Map(known?.sizes);
    const add = (entry: StoryPage | undefined, by: 1 | -1): void => {
      let last = -1;
      // The regions of a page stand in the order of their sections.
      for (const { section } of entry?.content.regions ?? []) {
        const own = this.version!.numberOf(section);
        if (own !== last) sizes.set(own, (sizes.get(own) ?? 0) + by);
        last = own;
      }
    };
    const most = Math.max(before.length, entries.length);
    for (let at = 0; at < most; at += 1) {
      if (before[at] === entries[at]) continue;
      add(before[at], -1);
      add(entries[at], 1);
    }
    for (const [section, size] of sizes) if (size === 0) sizes.delete(section);
    return { count: entries.length, sizes, entries, sections };
  }
}

/** What records are made from, for the pages of one version. */
class Source implements RecordSource {
  private readonly environmentsOf = new Map<number, PageEnvironment>();
  private readonly heights = new Map<number, number>();
  private readonly entries;

  constructor(
    private readonly version: Version,
    private readonly flow: StoryFlow,
    private readonly environments: PageEnvironments
  ) {
    this.entries = flow.pages();
  }

  /** The section that a page starts in, and whether the page opens it. */
  startOf(page: number): { readonly section: string; readonly opens: boolean } {
    const { start } = this.entries[page]!;
    const { blocks } = this.version;
    const block = start.at
      ? blocks[this.flow.positionOf(start.at.block)]!
      : blocks[blocks.length - 1]!;
    return { section: block.section, opens: this.flow.opensSection(start) };
  }

  running({ placed }: PageContent) {
    return this.version.input.running!.valuesOn(placed, this.version.story);
  }

  /** A header or footer shows the number of pages. */
  countsPages(furniture: PageFurniture | undefined): boolean {
    return [...(furniture?.headers.values() ?? []), ...(furniture?.footers.values() ?? [])].some(
      ({ pageFieldNeeds }) => pageFieldNeeds.hasNumPages
    );
  }

  private environmentOn(page: number): PageEnvironment {
    let own = this.environmentsOf.get(page);
    if (!own) {
      const { section, opens } = this.startOf(page);
      own = this.environments.of(section, this.counts(page), opens);
      this.environmentsOf.set(page, own);
    }
    return own;
  }

  private counts(page: number): PageCounts {
    return this.flow.countsAt(page);
  }

  private heightOn(page: number): number {
    let own = this.heights.get(page);
    if (own === undefined) {
      own = this.entries[page]!.content.area?.height ?? heightIn(this.environmentOn(page));
      this.heights.set(page, own);
    }
    return own;
  }

  private clipOn(page: number): LayoutBox {
    const { geometry, headerBottom, footerTop, section } = this.environmentOn(page);
    const { options } = this.version.sectionOf(section).context;
    const { margin, width } = geometry;
    const height = this.heightOn(page);
    return pageClipRegion(
      bodyAnchorFrameBase({
        pageNumber: page + 1,
        onPageParityRead: () => undefined,
        geometry,
        insets: { top: margin.top + headerBottom, bottom: margin.bottom + footerTop, height },
        contentWidth: width - margin.left - margin.right,
        contentHeight: height,
        ownerPartName: options.inlineDrawingLayout?.ownerPartName ?? '',
        compatibilityMode: options.compatibilityMode,
      })
    );
  }

  neighboursOf(position: number): PartNeighbours {
    if (isPlainBox(this.version.blocks[position]!.box)) return NO_NEIGHBOURS;
    const { section, at: own } = this.version.within(position);
    const { prepared, joins } = section;
    const [above, block, below] = [prepared[own - 1], prepared[own], prepared[own + 1]];
    const continuesAbove = joins(above, block) && !this.version.collapses(position);
    const continuesBelow = joins(block, below) && !this.version.collapses(position + 1);
    return {
      continuesAbove,
      continuesBelow,
      fillContinuesAbove: fillGroupJoins(above, block, continuesAbove),
      fillContinuesBelow: fillGroupJoins(block, below, continuesBelow),
    };
  }

  /** The page with its own text, with the corner of its sheet at the origin. */
  page(index: number, text: readonly BlockFragmentRecord[], content: PageContent): PageRecord {
    const fragments = withFrames(text, content.floats, (block) => this.flow.positionOf(block));
    const { section, opens } = this.startOf(index);
    const { geometry } = this.version.sectionOf(section).page;
    if (content.regions.length === 0 && this.entries[index]!.end.blankBefore)
      return paritySheetAt(index, 0, geometry, undefined);
    const separators = content.regions.flatMap(
      ({ section: own, separator, columns, top, bottom }) => {
        if (!separator) return [];
        const placed = this.columnsOf(own);
        // On a page that another section opened, the columns stand off its margin.
        const shift = columns[0]!.x - placed.lefts[0]!;
        const boxes = columnSeparatorBoxes(placed, top, bottom);
        return shift === 0 ? boxes : boxes.map((box) => ({ ...box, x: box.x + shift }));
      }
    );
    const { start } = this.entries[index]!;
    const stream: PageRecord['noteStream'] =
      start.at === null || (content.placed.length === 0 && content.notes)
        ? 'footnote-drain'
        : fragments.length === 0 && isEndNoteRun(section)
          ? 'endnote-overflow'
          : undefined;
    const drawings = content.floats.flatMap(({ record }) => record ?? []);
    const sheet = this.environments.frame(section, this.counts(index), opens, content);
    return {
      id: `page-${index}`,
      index,
      ...sheet,
      fragments,
      hasBodyPageFields: summarizeFlushedPage(fragments, 0).hasBodyPageFields,
      ...(stream ? { noteStream: stream } : {}),
      ...(drawings.length > 0 ? { anchoredDrawings: sortDrawingsForPaint(drawings) } : {}),
      ...(separators.length > 0 ? { columnSeparators: separators } : {}),
    };
  }

  /** The header and the footer of a page. */
  sheetAt(
    page: number,
    content: PageContent,
    fields: PageFields
  ): Pick<PageRecord, 'header' | 'footer'> {
    const { section, opens } = this.startOf(page);
    const { header, footer } = this.environments.sheet(
      section,
      this.counts(page),
      opens,
      fields,
      content
    );
    return { ...(header ? { header } : {}), ...(footer ? { footer } : {}) };
  }

  /** The page with its notes. */
  surround(page: PageRecord, index: number, content: PageContent, marks: NoteMarks): PageRecord {
    const { version, flow } = this;
    const { endNotes, footnotes, runs } = version;
    const { section, opens } = this.startOf(index);
    const notesPage = { ...version.notesPage(section), height: page.contentBox.height };
    const footer =
      content.notes && footnotes?.record(content.notes, notesPage, page.contentBox, marks);
    const top = isEndNoteRun(section) && !opens ? endNotes!.topOf(version.notesPage(section)) : 0;
    const ends =
      runs.size > 0 && content.regions.some((region) => isEndNoteRun(region.section))
        ? endNotes!.record(
            content.placed,
            (id) => version.blocks[flow.positionOf(id)]!,
            runs,
            notesPage,
            page.contentBox,
            top,
            marks
          )
        : null;
    return {
      ...page,
      ...(marks.size > 0 ? { fragments: blocksWithNoteMarks(page.fragments, marks) } : {}),
      ...(footer ? { footnotes: footer } : {}),
      ...(ends ? { endnotes: ends } : {}),
    };
  }

  private columnsOf(section: string) {
    const { properties, geometry } = this.version.sectionOf(section).page;
    const { left, right } = geometry.margin;
    return resolveSectionColumns(properties.columns, geometry.width - left - right);
  }

  /** Null for blocks without text of the story: the note area holds records of its own. */
  fragment(
    { block, position, placed, index, neighbours, opensPage }: PlacedPart,
    page: number,
    before?: BlockFragmentRecord | null
  ): BlockFragmentRecord | null {
    if (isPlainBox(block.box)) return null;
    const { section, at: own } = this.version.within(position);
    const isFlat = this.version.collapses(position);
    const { profile } = block.box;
    if (profile.kind === 'table') {
      if (!placed.rows) throw new Error('A part of a table without rows');
      return copyWithProof(placed.rows, {
        ...placed.rows,
        id: `${block.id}#f${index}`,
        fragmentIndex: index,
      });
    }
    const { regions } = this.entries[page]!.content;
    const column = regions.find((region) => region.section === block.section)!.columns[
      placed.column
    ]!;
    if (before && !opensPage && !isFlat && !block.room) {
      const moved = movedParagraph(before, placed, column.x);
      if (moved) return moved;
    }
    const { boxes, context, listItems } = section;
    const first = section.prepared[own] as PreparedParagraph;
    const entry =
      placed.beside?.entry ??
      (column.width === section.column.width
        ? first
        : (section.prepare(first, column.width) as PreparedParagraph));
    const bottom = this.heightOn(page);
    const { box } = block;
    const { lines, from, to, skips } = partLines(placed, profile, () =>
      boxes.linesOf(box as ParagraphBox, first)
    );
    return paragraphFragment(
      {
        entry,
        lines,
        from,
        to,
        skips: skips ?? null,
        placed,
        spaceAfter: isFlat ? 0 : block.space.after,
        isFlat,
        listItem: listItems?.get(entry.paragraph.id) ?? entry.listItem,
      },
      {
        index,
        continuesAbove: neighbours.continuesAbove,
        continuesBelow: neighbours.continuesBelow,
        fillContinuesAbove: neighbours.fillContinuesAbove,
        fillContinuesBelow: neighbours.fillContinuesBelow,
        columnLeft: column.x,
        columnWidth: column.width,
        bottom,
        opensPage,
        roomBelow: isFlat ? 0 : (block.room?.bottom ?? 0),
        clipDrawing: (drawing) =>
          clipInlineDrawingToBodyBand(
            drawing,
            columnPaperClip(this.clipOn(page), this.columnsOf(block.section), placed.column),
            bottom
          ),
        pageClip: () => this.clipOn(page),
      },
      context
    );
  }
}
