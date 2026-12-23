// The per-paragraph line index and the deleted-range projection derived from it.
//
// Extracted from semantic-interaction.ts, which owns the caret stops, hit regions and
// navigation built ON these: everything here is a pure read of one immutable layout,
// memoized per revision, with no knowledge of stops or selections.

import { pagesOf } from './flow/view/pages-of-layout.ts';
import type { SheetRecord } from './flow/layout-reader.ts';
import { lineSegments } from './line-segments.ts';
import {
  carryPageParagraphNames,
  hasSingleOwner,
  pageNamedParagraphs,
  paragraphFragmentsOnPage,
} from './story-fragments.ts';
import type { LayoutBox, LineRecord, SemanticLayout } from './semantic-records.ts';
import { lineAtPosition, paragraphFragmentsOf } from './semantic-records.ts';
import type { SemanticPosition } from './semantic-interaction.ts';

/**
 * Lines grouped by the paragraph they render, with the page each sits on.
 *
 * Memoized PER LAYOUT — a published layout is immutable, so the grouping is computed once
 * per revision instead of once per read. The reads this serves — caret geometry, span
 * lookup for a selection, text reconstruction — are all "the lines of ONE paragraph", and
 * answering them by scanning every line of every page made each one O(document); the
 * toolbar asks after every commit, so the scans multiplied per keystroke.
 */
export interface PlacedLine {
  readonly line: LineRecord;
  readonly pageIndex: number;
  readonly clipBox?: LayoutBox;
}

const paragraphLinesCache = new WeakMap<SemanticLayout, Map<string, PlacedLine[]>>();

/** A line on its page. The page's index follows from the layout that shows it. */
type PageLine = Omit<PlacedLine, 'pageIndex'>;

const placedOn = (lines: readonly PageLine[], pageIndex: number): PlacedLine[] =>
  lines.map((line) => ({ ...line, pageIndex }));

/**
 * One page's share of that index, remembered on the PAGE record.
 *
 * The composed map still has to be rebuilt per revision — a paragraph can move from one page
 * to the next — but the walk that produces it does not: incremental layout hands an untouched
 * page back as the same object, so typing re-walks the lines of one page rather than every
 * page in the document.
 */
const pageLinesCache = new WeakMap<SheetRecord, ReadonlyMap<string, readonly PageLine[]>>();

export function paragraphLinesIndex(layout: SemanticLayout): Map<string, PlacedLine[]> {
  const cached = paragraphLinesCache.get(layout);
  if (cached) return cached;
  const index = new Map<string, PlacedLine[]>();
  for (const page of layout.pages) {
    pageTraversals += 1;
    for (const [paragraphId, lines] of pageLines(page)) {
      const placed = placedOn(lines, page.index);
      const entry = index.get(paragraphId);
      if (entry) entry.push(...placed);
      else index.set(paragraphId, placed);
    }
  }
  // Answers already handed out stay the answers: a reader never sees two arrays for one
  // paragraph of one layout. They hold exactly the lines the index just collected.
  const requested = requestedParagraphLines.get(layout);
  if (requested) {
    for (const [paragraphId, placed] of requested) {
      if (placed.length > 0) index.set(paragraphId, placed as PlacedLine[]);
    }
    requestedParagraphLines.delete(layout);
  }
  paragraphLinesCache.set(layout, index);
  return index;
}

const requestedParagraphLines = new WeakMap<SemanticLayout, Map<string, readonly PlacedLine[]>>();

let pageTraversals = 0;

/** @internal Pages visited by paragraph line reads so far, for bounded-work tests. */
export function paragraphLinesPageTraversals(): number {
  return pageTraversals;
}

/** Read one paragraph from the pages that name it, without an index of every other one. */
export function paragraphLinesFor(
  layout: SemanticLayout,
  paragraphId: string
): readonly PlacedLine[] {
  const complete = paragraphLinesCache.get(layout);
  if (complete) return complete.get(paragraphId) ?? [];
  let requested = requestedParagraphLines.get(layout);
  if (!requested) requestedParagraphLines.set(layout, (requested = new Map()));
  const known = requested.get(paragraphId);
  if (known) return known;
  const pages = pagesOf(layout);
  const result = pages.indexesNaming(paragraphId).flatMap((at) => {
    pageTraversals += 1;
    const lines = pageLinesFor(pages.page(at)!.record, paragraphId);
    // A layout can show some pages of another one, each under its own index.
    return lines ? placedOn(lines, layout.pages[at]!.index) : [];
  });
  requested.set(paragraphId, result);
  return result;
}

/** Paragraphs that a page answers one by one before it indexes all its lines. */
const SPARSE_READS = 32;
const requestedPageLines = new WeakMap<SheetRecord, Map<string, readonly PageLine[] | undefined>>();

/** @internal `to` draws the same lines on the same page as `from`; only marker labels moved. */
export function carryPageLines(from: SheetRecord, to: SheetRecord): void {
  const complete = pageLinesCache.get(from);
  if (complete) pageLinesCache.set(to, complete);
  const requested = requestedPageLines.get(from);
  if (requested) requestedPageLines.set(to, new Map(requested));
  carryPageParagraphNames(from, to);
}

/** A caret read must not allocate entries for every other paragraph on a changed page. */
function pageLinesFor(page: SheetRecord, paragraphId: string): readonly PageLine[] | undefined {
  const complete = pageLinesCache.get(page);
  if (complete) return complete.get(paragraphId);
  // Page membership already records misses. Counting them toward the
  // threshold would index distant pages when the next layout reuses them.
  if (!pageNamedParagraphs(page).has(paragraphId)) return undefined;
  let requested = requestedPageLines.get(page);
  if (requested?.has(paragraphId)) return requested.get(paragraphId);
  if (requested && requested.size >= SPARSE_READS) return pageLines(page).get(paragraphId);
  let found: PageLine[] | undefined;
  for (const fragment of paragraphFragmentsOnPage(page)) {
    if (fragment.paragraphId !== paragraphId && hasSingleOwner(fragment)) continue;
    for (const line of fragment.lines) {
      // Merged paragraphs can draw a member whose id differs from the fragment and line.
      // Inspect ownership without building segment arrays for unrelated ordinary lines.
      if (
        line.range.paragraphId !== paragraphId &&
        !line.spans.some((span) => span.range.paragraphId === paragraphId) &&
        !line.drawings?.some((drawing) => drawing.paragraphId === paragraphId)
      )
        continue;
      if (!lineSegments(line).some((segment) => segment.paragraphId === paragraphId)) continue;
      (found ??= []).push({
        line,
        ...(fragment.clipToBox ? { clipBox: fragment.box } : {}),
      });
    }
  }
  if (!requested) requestedPageLines.set(page, (requested = new Map()));
  requested.set(paragraphId, found);
  return found;
}

function pageLines(page: SheetRecord): ReadonlyMap<string, readonly PageLine[]> {
  const cached = pageLinesCache.get(page);
  if (cached) return cached;
  const index = new Map<string, PageLine[]>();
  /**
   * Under every paragraph the line carries, not just the one it names.
   *
   * A merged line belongs to two paragraphs, and a caret walking either of them has to find
   * it. An ordinary line has one segment and lands in exactly the one bucket it always did.
   */
  const indexLine = (line: LineRecord, clipBox?: LayoutBox): void => {
    for (const segment of lineSegments(line)) {
      const placed = { line, ...(clipBox ? { clipBox } : {}) };
      const entry = index.get(segment.paragraphId);
      if (entry) entry.push(placed);
      else index.set(segment.paragraphId, [placed]);
    }
  };
  const indexFragments = (
    fragments: readonly import('./semantic-records.ts').BlockFragmentRecord[]
  ): void => {
    const visit = (
      blocks: readonly import('./semantic-records.ts').BlockFragmentRecord[]
    ): void => {
      for (const block of blocks) {
        if (block.kind === 'paragraph') {
          for (const line of block.lines) indexLine(line, block.clipToBox ? block.box : undefined);
          continue;
        }
        for (const row of block.rows) {
          if (row.isHeaderRepeat) continue;
          for (const cell of row.cells) visit(cell.blocks);
        }
      }
    };
    visit(fragments);
  };
  // Body first — primary story for caret stops built elsewhere via paragraphFragmentsOf.
  for (const fragment of paragraphFragmentsOf(page)) {
    for (const line of fragment.lines)
      indexLine(line, fragment.clipToBox ? fragment.box : undefined);
  }
  // Furniture paragraphs share this index so formatting / paragraphTextFromLayout can
  // resolve an open header/footer selection. documentOrder and caretStops stay body-only.
  if (page.header) indexFragments(page.header.fragments);
  if (page.footer) indexFragments(page.footer.fragments);
  // Note stories (footnotes/endnotes) — same formatting lane as furniture; not body order.
  for (const area of [page.footnotes, page.endnotes]) {
    if (!area) continue;
    for (const note of area.notes) indexFragments(note.fragments);
  }
  requestedPageLines.delete(page);
  pageLinesCache.set(page, index);
  return index;
}

/**
 * The line a position sits on, asked of the paragraph's OWN lines first.
 *
 * `lineAtPosition` walks every line of every page, building that list as it goes. The reads
 * that ask it — "is a drawing selected?" among them — run once per published snapshot, so on
 * a long document each one allocated and walked the whole document's lines to answer a
 * question about one paragraph.
 *
 * The full walk is still the fallback, never dropped: a line can carry a paragraph through an
 * inline drawing alone, which has no segment for the index to file it under.
 */
export function lineAtIndexedPosition(
  layout: SemanticLayout,
  paragraphId: string,
  offset: number
): LineRecord | null {
  const placed = paragraphLinesFor(layout, paragraphId);
  if (placed && placed.length > 0) {
    const hit = lineAtPosition(
      layout,
      paragraphId,
      offset,
      placed.map((entry) => entry.line)
    );
    if (hit) return hit;
  }
  return lineAtPosition(layout, paragraphId, offset);
}

/**
 * A paragraph's deleted model ranges, coalesced across every line that carries them.
 *
 * `LineRecord.deletedRanges` is CLIPPED to each line, so a deletion that wraps publishes one
 * slice per line and every wrap boundary looks like a range edge. Merging adjacent and
 * overlapping slices restores the deletion's true extent, so an insertion aimed inside the
 * region relocates past ALL of it rather than to the nearest wrap boundary.
 *
 * Memoized per layout: a published layout is immutable, and the stop builder asks once per
 * line of the paragraph.
 */
const paragraphDeletedRangesCache = new WeakMap<
  SemanticLayout,
  Map<string, readonly { start: number; end: number }[]>
>();

export function paragraphDeletedRanges(
  layout: SemanticLayout,
  paragraphId: string
): readonly { start: number; end: number }[] {
  let byParagraph = paragraphDeletedRangesCache.get(layout);
  if (!byParagraph) {
    byParagraph = new Map();
    paragraphDeletedRangesCache.set(layout, byParagraph);
  }
  const cached = byParagraph.get(paragraphId);
  if (cached) return cached;
  const collected: { start: number; end: number }[] = [];
  for (const { line } of paragraphLinesFor(layout, paragraphId) ?? []) {
    // A merged line indexes under both members but expresses `deletedRanges` in the offsets
    // of the paragraph it NAMES (merged-paragraph-ranges.ts); the other member's are dropped.
    if (line.range.paragraphId !== paragraphId) continue;
    for (const range of line.deletedRanges ?? []) {
      collected.push({ start: range.start, end: range.end });
    }
  }
  collected.sort((a, b) => a.start - b.start);
  const merged: { start: number; end: number }[] = [];
  for (const range of collected) {
    const last = merged[merged.length - 1];
    // `<=` merges the wrap slices AND identical copies — a shared header/footer part paints
    // its lines once per page, so the same slice arrives once per sheet.
    if (last && range.start <= last.end) last.end = Math.max(last.end, range.end);
    else merged.push(range);
  }
  byParagraph.set(paragraphId, merged);
  return merged;
}

/**
 * True when this offset sits strictly INSIDE deleted content.
 *
 * The boundaries are kept: the position immediately before a deletion and the one immediately
 * after it are both real places to put a caret, and dropping them would make the deletion
 * unreachable — including for the accept or reject that resolves it.
 */
export function insideDeletedContent(
  ranges: readonly { start: number; end: number }[],
  offset: number
): boolean {
  for (const range of ranges) {
    if (offset > range.start && offset < range.end) return true;
  }
  return false;
}

/**
 * Where an INSERT aimed at this position actually lands: past any deletion it sits inside.
 *
 * The caret may rest anywhere in struck text — the tracked lane's rule
 * (`tree-op-tracked.ts`): all-markup shows the words, so the reader can put the caret
 * between two of them. What may NOT happen is new content landing inside the `w:del`,
 * where it would serialize as `w:t` under a wrapper that requires `w:delText` and be taken
 * down by an accept of someone else's deletion. A deletion stays contiguous, so the words
 * go after it — the order a replacement reads in.
 *
 * RANGE endpoints are not this function's business: a drag may legitimately cover deleted
 * text, so callers adjust only collapsed insertion points.
 */
export function positionPastDeletion(
  layout: SemanticLayout,
  position: SemanticPosition
): SemanticPosition {
  for (const range of paragraphDeletedRanges(layout, position.paragraphId)) {
    if (position.offset > range.start && position.offset < range.end) {
      return { paragraphId: position.paragraphId, offset: range.end };
    }
  }
  return position;
}

/** {@link positionPastDeletion} for one offset of one paragraph. */
export function offsetPastDeletion(
  layout: SemanticLayout,
  paragraphId: string,
  offset: number
): number {
  return positionPastDeletion(layout, { paragraphId, offset }).offset;
}
