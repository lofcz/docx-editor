// The page tree of a published layout.
//
// Readers still get a `SemanticLayout`. This gives them its pages as a tree. A layout that was
// made from another one is announced with `followLayout`, so its tree shares all that stayed.

import type { SemanticLayout } from '../../semantic-records.ts';
import { followPages, pagesFrom, type LayoutPages } from './layout-pages.ts';

const known = new WeakMap<SemanticLayout, LayoutPages>();

export function pagesOf(layout: SemanticLayout): LayoutPages {
  let pages = known.get(layout);
  if (!pages) known.set(layout, (pages = pagesFrom(layout.pages, layout.revision)));
  return pages;
}

/** `next` was made from `previous`. Unsettled: some of its pages can still change. */
export function followLayout(
  previous: SemanticLayout,
  next: SemanticLayout,
  settled = true
): LayoutPages {
  const before = pagesOf(previous);
  const pages = known.get(next);
  if (pages?.sharesWith(before) && pages.settled === settled) return pages;
  const followed = followPages(before, next.pages, next.revision, settled);
  known.set(next, followed);
  return followed;
}

/** The same for a layout that only wraps another one: the tree goes on if anybody read it. */
export function carryPages(previous: SemanticLayout, next: SemanticLayout): void {
  if (previous !== next && known.has(previous) && !known.has(next)) followLayout(previous, next);
}
