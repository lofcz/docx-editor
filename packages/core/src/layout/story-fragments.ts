// Which fragments a page draws, across every story on it.
//
// Its own module because `semantic-records.ts` is at its line cap and this is a distinct
// question: that file defines the RECORDS a layout publishes, and this answers where to look
// for one when the caret could be in any story.

import { paragraphFragmentsOf, paragraphFragmentsOfBlocks } from './semantic-records.ts';
import type { SheetRecord } from './flow/layout-reader.ts';
import type { BlockFragmentRecord, ParagraphFragmentRecord } from './semantic-records.ts';

/**
 * Every paragraph fragment a page DRAWS, in any story.
 *
 * `page.fragments` is the body's alone. A header, a footer and each note hang their own
 * fragments off the page beside it, and a caret can be in any of them — so a walk that stops
 * at the body answers "this paragraph is not laid out" for a paragraph the user is looking at.
 *
 * BEWARE what these records carry. The fragments are attached unmodified, so a header's
 * positions are relative to its own story box and a note's to its note area, and one header
 * story object is attached to every page it applies to. This is the right walk for identity
 * questions — which fragment draws this paragraph, what marker does it have — and the wrong
 * one for geometry, until the caller also carries the story's own box.
 *
 * Memoized per page, like {@link paragraphFragmentsOfBlocks} is per blocks array. Page records
 * are identity-stable across incremental passes, and `markerOf` calls this once per touched
 * paragraph: rebuilding the array per call made a select-all indent quadratic with a bigger
 * constant than the body-only walk it replaced.
 */
const storyFragmentMemos = new WeakMap<SheetRecord, ParagraphFragmentRecord[]>();

export function paragraphFragmentsOnPage(page: SheetRecord): ParagraphFragmentRecord[] {
  const cached = storyFragmentMemos.get(page);
  if (cached) return cached;
  const found = [...paragraphFragmentsOf(page)];
  for (const story of [page.header, page.footer]) {
    if (story) found.push(...paragraphFragmentsOfBlocks(story.fragments));
  }
  for (const area of [page.footnotes, page.endnotes]) {
    if (!area) continue;
    for (const note of area.notes) found.push(...paragraphFragmentsOfBlocks(note.fragments));
  }
  storyFragmentMemos.set(page, found);
  return found;
}

// Body line placement assigns the same w:p (CT_P, ECMA-376 Part 1
// §17.3.1.22) to the line, its spans and its inline drawings. A merged
// paragraph can remap them. Keep this fact only for the exact fragment
// that placement published, never for a copy with different lines.
const ordinary = new WeakSet<ParagraphFragmentRecord>();

/**
 * @internal Only body line placement can prove that every line, span, and inline
 * drawing names the enclosing paragraph. Never carry the proof to a copy.
 */
export function rememberSingleOwner(fragment: ParagraphFragmentRecord): void {
  ordinary.add(fragment);
}

/** True only for an original body fragment with proven paragraph ownership. */
export function hasSingleOwner(fragment: ParagraphFragmentRecord): boolean {
  return ordinary.has(fragment);
}

/**
 * Every w:p (CT_P, ECMA-376 Part 1 §17.3.1.22) named by a fragment, line, span or drawing, for
 * each story of the page: its text, its header, its footer and its notes.
 *
 * A superset of the paragraphs the page draws. A read for a paragraph the page never names,
 * such as the one Enter just created, then skips the page in one lookup. Without it, each new
 * paragraph walked every line of every page before the caret could be placed.
 *
 * The names of a story are kept with the list of its blocks, which a page that only moves keeps.
 */
const pageNamesCache = new WeakMap<SheetRecord, readonly ReadonlySet<string>[]>();
const storyNamesCache = new WeakMap<readonly BlockFragmentRecord[], ReadonlySet<string>>();

function storyNames(blocks: readonly BlockFragmentRecord[]): ReadonlySet<string> {
  const cached = storyNamesCache.get(blocks);
  if (cached) return cached;
  const named = new Set<string>();
  for (const fragment of paragraphFragmentsOfBlocks(blocks)) {
    named.add(fragment.paragraphId);
    if (hasSingleOwner(fragment)) continue;
    for (const line of fragment.lines ?? []) {
      named.add(line.range.paragraphId);
      for (const span of line.spans) named.add(span.range.paragraphId);
      for (const drawing of line.drawings ?? []) named.add(drawing.paragraphId);
    }
  }
  storyNamesCache.set(blocks, named);
  return named;
}

/** @internal Caller proves that all fragments and lines name the same paragraphs on this page. */
export function carryPageParagraphNames(from: SheetRecord, to: SheetRecord): void {
  const names = pageNamesCache.get(from);
  if (names) pageNamesCache.set(to, names);
}

/** The names on a page, a set for each story that shows text. The page's own text is the first. */
export function pageStoryNames(page: SheetRecord): readonly ReadonlySet<string>[] {
  const cached = pageNamesCache.get(page);
  if (cached) return cached;
  const names = [
    page.fragments,
    ...[page.header, page.footer].flatMap((story) => (story ? [story.fragments] : [])),
    ...[page.footnotes, page.endnotes].flatMap(
      (area) => area?.notes.map(({ fragments }) => fragments) ?? []
    ),
  ].map(storyNames);
  pageNamesCache.set(page, names);
  return names;
}

export function pageNamedParagraphs(page: SheetRecord): ReadonlySet<string> {
  const names = pageStoryNames(page);
  return names.length === 1 ? names[0]! : new Set(names.flatMap((story) => [...story]));
}

/** Whether a story of the page names the paragraph. */
export function pageNamesParagraph(page: SheetRecord, id: string): boolean {
  return pageStoryNames(page).some((story) => story.has(id));
}

/** Use a known absence without reading deferred rows just to populate the cache. */
export function pageMayNameParagraph(page: SheetRecord, id: string): boolean {
  return pageNamesCache.get(page)?.some((story) => story.has(id)) ?? true;
}
