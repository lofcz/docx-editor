// The page tree of a published layout.
//
// Readers still get a `SemanticLayout`. This gives them its pages as a tree. A layout that was
// made from another one is announced with `followLayout`, so its tree shares all that stayed.

import { weakRefOf, type WeakRefOf } from '../../../store/package/weak-ref.ts';
import type { SemanticLayout } from '../../semantic-records.ts';
import { followPages, pagesFrom, type LayoutPages } from './layout-pages.ts';

const known = new WeakMap<SemanticLayout, LayoutPages>();

/** The layout that a layout without a tree was made from. */
const madeFrom = new WeakMap<SemanticLayout, WeakRefOf<SemanticLayout>>();

export function pagesOf(layout: SemanticLayout): LayoutPages {
  let pages = known.get(layout);
  if (pages) return pages;
  let origin = madeFrom.get(layout)?.deref();
  while (origin && !known.has(origin)) origin = madeFrom.get(origin)?.deref();
  pages = origin
    ? followPages(known.get(origin)!, layout.pages, layout.revision)
    : pagesFrom(layout.pages, layout.revision);
  known.set(layout, pages);
  madeFrom.delete(layout);
  return pages;
}

/**
 * `next` was made from `previous`. Unsettled: some of its pages can still change. `changed` are
 * the only pages that differ, in order, when the maker knows them: count and numbers are the same.
 */
export function followLayout(
  previous: SemanticLayout,
  next: SemanticLayout,
  settled = true,
  changed?: readonly number[]
): LayoutPages {
  const before = pagesOf(previous);
  const pages = known.get(next);
  if (pages?.sharesWith(before) && pages.settled === settled) return pages;
  const followed = followPages(before, next.pages, next.revision, settled, changed);
  known.set(next, followed);
  return followed;
}

/** The pages of `layout` as a version after `previous`, also when nobody announced it. */
export function pagesAfter(previous: LayoutPages, layout: SemanticLayout): LayoutPages {
  const pages = known.get(layout);
  if (pages?.sharesWith(previous)) return pages;
  const followed = followPages(previous, layout.pages, layout.revision, pages?.settled);
  if (!pages) known.set(layout, followed);
  return followed;
}

/**
 * The same for a layout on the way to a published one. A pass makes several, and most are never
 * read: the tree of the first one that is read follows the last tree there is.
 */
export function carryPages(previous: SemanticLayout, next: SemanticLayout): void {
  if (previous !== next && !known.has(next)) madeFrom.set(next, weakRefOf(previous));
}
