// The pages of one layout as a tree, and how one version follows another.
//
// Readers ask this for a page by index, height or name. Each answer costs the depth of the tree.
// `followPages` compares the list of pages of a layout with the list before, once for each layout;
// no reader does that for itself. A maker that knows its changed pages names them instead.

import {
  PersistentSequence,
  type Measure,
  type SequencePosition,
} from '../../../store/story-index/persistent-sequence.ts';
import { sequenceChanges, type SequenceChange } from '../../../store/story-index/sequence-diff.ts';
import { SequenceLocator } from '../../../store/story-index/sequence-locator.ts';
import { SHEET_GUTTER_PT } from '../../section-page-furniture.ts';
import type { BlockFragmentRecord, PageRecord } from '../../semantic-records.ts';
import {
  pageNamesParagraph,
  pageStoryNames,
  paragraphFragmentsOnPage,
} from '../../story-fragments.ts';
import { numberAfter, PAGE_SUMS, type PageEntry, type PageSums } from '../page-entry.ts';
import type { LayoutReader, PageView, SettleScope, Settling } from '../layout-reader.ts';
import type { FlowPlace } from '../flow-token.ts';
import { sameBlocks, sameSheet, sheetOf } from './sheet-record.ts';

/** A finished page. Its start and end tokens come with the page filler. */
export type SheetEntry = Pick<
  PageEntry<PageRecord>,
  'kind' | 'id' | 'height' | 'dirty' | 'restart' | 'parity' | 'content'
>;
type Sheets = PersistentSequence<SheetEntry, PageSums>;

const SHEET_SUMS: Measure<SheetEntry, PageSums> = PAGE_SUMS;

/** Heights add up without rounding in this unit, so a sum does not depend on its order. */
const EXACT = 2 ** 20;
const exact = (points: number): number => Math.round(points * EXACT) / EXACT;

let nextSheet = 1;

/** The number that the driver gave a page. */
const numberOf = (page: PageRecord): number => page.pageFieldSource?.pageNumber ?? page.index + 1;

/** The number of a page that does not go on from the page before it. */
function restartOf(page: PageRecord, before: PageRecord | undefined): number | undefined {
  const number = numberOf(page);
  return number === (before ? numberOf(before) + 1 : 1) ? undefined : number;
}

function entryOf(page: PageRecord, before: PageRecord | undefined, id?: string): SheetEntry {
  const restart = restartOf(page, before);
  return {
    kind: 'page',
    id: id ?? `s${nextSheet++}`,
    height: exact(page.box.height + SHEET_GUTTER_PT),
    dirty: false,
    ...(restart === undefined ? {} : { restart }),
    content: page,
  };
}

/** A control's name among the names on a page. Paragraph ids never start like this. */
const controlName = (controlId: string): string => `\0control ${controlId}`;

/** The paragraphs of each story on a page, and its content controls. */
type PageNameSets = readonly ReadonlySet<string>[];

function namesOn(page: PageRecord): PageNameSets {
  const stories = pageStoryNames(page);
  if (!page.contentControls?.length) return stories;
  return [...stories, new Set(page.contentControls.map(({ id }) => controlName(id)))];
}

/** The names that `names` has and `others` has not. A set in both is not read. */
function* namesBeyond(names: PageNameSets, others: PageNameSets = []): Generator<string> {
  for (const own of names) {
    if (others.includes(own)) continue;
    for (const name of own) if (!others.some((other) => other.has(name))) yield name;
  }
}

const NO_IDS: ReadonlySet<string> = new Set();

/**
 * Which pages name a paragraph or a control, for the versions of one document. It answers for one version at
 * a time and goes to another, later or earlier, for the price of the pages that differ.
 */
class PageNames {
  private at: LayoutPages | null = null;
  private readonly sheets = new Map<string, Set<string>>();

  go(pages: LayoutPages): void {
    const { at } = this;
    if (at === pages) return;
    const { sheets } = pages;
    const changes = at
      ? pages.changesFrom(at)
      : [{ from: 0, to: 0, nextFrom: 0, nextTo: sheets.size }];
    // A sheet that stays changes only the names that came or went. After an Enter in a list, all
    // later sheets have other markers and the same names.
    const now = new Map<string, PageNameSets>();
    for (const { nextFrom, nextTo } of changes)
      for (const { id, content } of sheets.iterate(nextFrom, nextTo)) now.set(id, namesOn(content));
    const known = new Map<string, PageNameSets>();
    for (const { from, to } of changes)
      for (const { id, content } of at?.sheets.iterate(from, to) ?? []) {
        const names = namesOn(content);
        known.set(id, names);
        for (const name of namesBeyond(names, now.get(id))) this.remove(name, id);
      }
    for (const [id, names] of now)
      for (const name of namesBeyond(names, known.get(id))) this.add(name, id);
    this.at = pages;
  }

  private remove(name: string, id: string): void {
    const ids = this.sheets.get(name);
    if (ids?.delete(id) && ids.size === 0) this.sheets.delete(name);
  }

  private add(name: string, id: string): void {
    const ids = this.sheets.get(name);
    if (ids) ids.add(id);
    else this.sheets.set(name, new Set([id]));
  }

  /** The ids of the pages with a name, in no order. */
  idsOf(name: string): ReadonlySet<string> {
    return this.sheets.get(name) ?? NO_IDS;
  }
}

/** What all versions of one document share. */
interface Lineage {
  /** Where a page is, by id. It answers for one version at a time, as the names do. */
  readonly places: SequenceLocator<SheetEntry, PageSums>;
  names: PageNames | null;
  /** Name lookups so far that read the pages, because there is no index yet. */
  scans: number;
  /** Counts the versions of the document. */
  versions: number;
}

/** How a version came from another one, so nobody has to compare the two again. */
interface Origin {
  readonly version: number;
  readonly changes: readonly SequenceChange[];
}

/** A layout made for one question gets its answer from its pages, without an index of them. */
const SCANS = 4;

/** The pages of one published layout. Never changes. */
export class LayoutPages implements LayoutReader {
  /** @internal */
  readonly version: number;
  private readonly views = new Map<number, PageView>();

  /** @internal Use {@link pagesFrom} or {@link followPages}. */
  constructor(
    readonly revision: number,
    readonly sheets: Sheets,
    /** The driver's list. Only {@link followPages} reads it. */
    readonly driver: readonly PageRecord[],
    readonly settled: boolean,
    /** @internal */
    readonly lineage: Lineage,
    private readonly origin: Origin | null = null
  ) {
    this.version = lineage.versions += 1;
  }

  get count(): number {
    return this.sheets.size;
  }

  get pageCount(): Settling<number> {
    return { value: this.sheets.size, settled: this.settled };
  }

  /** Height of the stack. The last sheet has no gap below it. */
  get height(): Settling<number> {
    const { height } = this.sheets.summary;
    return { value: height === 0 ? 0 : height - SHEET_GUTTER_PT, settled: this.settled };
  }

  page(index: number): PageView | undefined {
    const known = this.views.get(index);
    if (known) return known;
    const item = this.sheets.get(index);
    return item && this.view({ index, item, before: this.sheets.before(index) });
  }

  pageById(id: string): PageView | undefined {
    const index = this.indexOfSheet(id);
    return index < 0 ? undefined : this.page(index);
  }

  /** The page at a height on the stack. A gap belongs to the page above it. */
  pageAtHeight(y: number): PageView | undefined {
    if (this.sheets.size === 0) return undefined;
    const found = this.sheets.find((sums) => sums.height > y);
    return found ? this.view(found) : this.page(this.sheets.size - 1);
  }

  pageOf(place: FlowPlace): PageView | undefined {
    const pages = this.indexesNaming(place.block);
    const at = pages.find((index) => holds(this.sheets.get(index)!.content, place)) ?? pages[0];
    return at === undefined ? undefined : this.page(at);
  }

  /** The pages with a line, a drawing or a mark of a paragraph, in order. */
  pagesNaming(paragraphId: string): readonly PageView[] {
    return this.indexesNaming(paragraphId).map((index) => this.page(index)!);
  }

  indexesNaming(paragraphId: string): readonly number[] {
    return this.indexesWith(paragraphId, (page) => pageNamesParagraph(page, paragraphId));
  }

  /**
   * {@link indexesNaming} when the names of the pages are indexed already, else null: a reader
   * that can stop at an early page does not read the later ones to build the index.
   */
  knownIndexesNaming(paragraphId: string): readonly number[] | null {
    return this.lineage.names ? this.indexesOf(paragraphId) : null;
  }

  /** The pages with a part of a content control, in order. */
  indexesOfControl(controlId: string): readonly number[] {
    return this.indexesWith(
      controlName(controlId),
      ({ contentControls }) => contentControls?.some(({ id }) => id === controlId) ?? false
    );
  }

  private indexesWith(name: string, names: (page: PageRecord) => boolean): readonly number[] {
    const { lineage } = this;
    if (lineage.names || lineage.scans >= SCANS) return this.indexesOf(name);
    lineage.scans += 1;
    const found: number[] = [];
    let index = 0;
    for (const { content } of this.sheets.iterate()) {
      if (names(content)) found.push(index);
      index += 1;
    }
    return found;
  }

  /** The pages `[from, to)` are the same pages, at the same places, in `before`. */
  keeps(before: LayoutPages, from: number, to: number): boolean {
    return this.changesFrom(before).every(
      (change) => change.from >= to || (change.to <= from && change.to === change.nextTo)
    );
  }

  /** The pages that differ from another version: `from` and `to` are places in `before`. */
  changesFrom(before: LayoutPages): readonly SequenceChange[] {
    if (before === this) return [];
    return this.sharesWith(before) && this.origin?.version === before.version
      ? this.origin.changes
      : sequenceChanges(before.sheets, this.sheets);
  }

  /** Both are versions of one document, so lookups go from one to the other. */
  sharesWith(other: LayoutPages): boolean {
    return other.lineage === this.lineage;
  }

  isSettled(_scope: SettleScope): boolean {
    return this.settled;
  }

  private indexesOf(name: string): number[] {
    const names = (this.lineage.names ??= new PageNames());
    names.go(this);
    return [...names.idsOf(name)]
      .map((id) => this.indexOfSheet(id))
      .sort((left, right) => left - right);
  }

  private indexOfSheet(id: string): number {
    const { places } = this.lineage;
    places.adopt(this.sheets);
    return places.indexOf(id);
  }

  private view({ index, item, before }: SequencePosition<SheetEntry, PageSums>): PageView {
    const known = this.views.get(index);
    if (known) return known;
    const { content } = item;
    const view: PageView = {
      id: item.id,
      index,
      top: before.height,
      height: content.box.height,
      number: { value: item.restart ?? numberAfter(before), settled: this.settled },
      get record() {
        return sheetOf(content);
      },
    };
    this.views.set(index, view);
    return view;
  }
}

function holds(page: PageRecord, { block, offset }: FlowPlace): boolean {
  return paragraphFragmentsOnPage(page).some(
    ({ paragraphId, lines }) =>
      paragraphId === block &&
      lines.some(({ range }) => range.start <= offset && offset <= range.end)
  );
}

/** The pages of a layout that follows no other. */
export function pagesFrom(
  driver: readonly PageRecord[],
  revision: number,
  settled = true
): LayoutPages {
  let before: PageRecord | undefined;
  const entries = driver.map((page) => {
    const entry = entryOf(page, before);
    before = page;
    return entry;
  });
  return new LayoutPages(revision, PersistentSequence.from(SHEET_SUMS, entries), driver, settled, {
    places: new SequenceLocator(({ id }) => id),
    names: null,
    scans: 0,
    versions: 0,
  });
}

/** Pages `[from, to)` before are pages `[nextFrom, nextTo)` now; all others stay. */
function changedRuns(
  before: readonly PageRecord[],
  after: readonly PageRecord[]
): SequenceChange[] {
  const stays = (was: number, now: number): boolean =>
    sameSheet(before[was]!, after[now]!) &&
    restartOf(before[was]!, before[was - 1]) === restartOf(after[now]!, after[now - 1]);
  // Later pages of a plain edit are the same objects, and so are the pages before them.
  let end = 0;
  const least = Math.min(before.length, after.length);
  let start = 0;
  while (start < least && before[start] === after[start]) start += 1;
  if (start === before.length && start === after.length) return [];
  const grown = after.length - before.length;
  for (let at = before.length - 1; at > start && end < least - start; at -= 1, end += 1)
    if (before[at] !== after[at + grown] || before[at - 1] !== after[at + grown - 1]) break;
  while (end < least - start && stays(before.length - 1 - end, after.length - 1 - end)) end += 1;
  const [to, nextTo] = [before.length - end, after.length - end];
  // Between the ends, a sheet is found again by its text: an edit in several places leaves most
  // pages between them as they were.
  const places = new Map<BlockFragmentRecord, number>();
  for (let at = start; at < to; at += 1) {
    const [first] = before[at]!.fragments;
    if (first) places.set(first, at);
  }
  const runs: SequenceChange[] = [];
  let [from, nextFrom] = [start, start];
  for (let at = start; at < nextTo; at += 1) {
    const [first] = after[at]!.fragments;
    const was = first && places.get(first);
    if (was === undefined || was < from || !stays(was, at)) continue;
    if (was > from || at > nextFrom) runs.push({ from, to: was, nextFrom, nextTo: at });
    from = was + 1;
    nextFrom = at + 1;
  }
  if (to > from || nextTo > nextFrom) runs.push({ from, to, nextFrom, nextTo });
  return runs;
}

/**
 * A page goes on as the sheet with its blocks, else as the sheet that began with its first block,
 * else as the next sheet that nobody took. So a page put in between gets a new sheet, and the
 * pages after it keep theirs.
 */
function sheetIds(
  before: readonly SheetEntry[],
  after: readonly PageRecord[]
): readonly (string | undefined)[] {
  const holding = new Map<string, SheetEntry>();
  for (const sheet of before) {
    const [first] = sheet.content.fragments;
    if (first) holding.set(first.id, sheet);
  }
  const ids: (string | undefined)[] = after.map(() => undefined);
  const take = (same: (sheet: SheetEntry, page: PageRecord) => boolean): void => {
    after.forEach((page, at) => {
      const [first] = page.fragments;
      const sheet = first && holding.get(first.id);
      if (!sheet || ids[at] || !same(sheet, page)) return;
      ids[at] = sheet.id;
      holding.delete(first.id);
    });
  };
  take((sheet, page) => sameBlocks(sheet.content.fragments, page.fragments));
  take(() => true);
  const taken = new Set(ids);
  const free = before.map(({ id }) => id).filter((id) => !taken.has(id));
  return ids.map((id) => id ?? free.shift());
}

/**
 * The pages of the next layout. A page that shows the same sheet stays the same entry, also when
 * it moved. A page with another content keeps the id of the page it replaces.
 */
export function followPages(
  previous: LayoutPages,
  driver: readonly PageRecord[],
  revision: number,
  settled = true,
  changed?: readonly number[]
): LayoutPages {
  let { sheets } = previous;
  let runs: readonly SequenceChange[] = [];
  if (changed && driver.length === previous.driver.length)
    runs = changed.map((at) => ({ from: at, to: at + 1, nextFrom: at, nextTo: at + 1 }));
  else if (driver !== previous.driver) runs = changedRuns(previous.driver, driver);
  // From the end, so the places of the earlier runs stay valid.
  for (const { from, to, nextFrom, nextTo } of [...runs].reverse()) {
    const pages = driver.slice(nextFrom, nextTo);
    const ids = sheetIds([...sheets.iterate(from, to)], pages);
    const fresh = pages.map((page, index) =>
      entryOf(page, driver[nextFrom + index - 1], ids[index])
    );
    sheets = sheets.splice(from, to, fresh);
  }
  return new LayoutPages(revision, sheets, driver, settled, previous.lineage, {
    version: previous.version,
    changes: runs,
  });
}
