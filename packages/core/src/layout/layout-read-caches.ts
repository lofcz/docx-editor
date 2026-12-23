import { carryPages } from './flow/view/pages-of-layout.ts';
import { carryBodyOnlyPages } from './previous-body-pages.ts';
import { carryTableCaretContexts } from './table-caret-context.ts';
import type { SemanticLayout } from './semantic-records.ts';

/**
 * Carry geometry-free reads through metadata wrappers that preserve paragraph membership.
 *
 * The page tree goes on from `known`, the layout that readers have. A pass makes its pages without
 * content controls and adds them at the end, so the pages in between differ from both.
 */
export function carryLayoutReadCaches(
  previous: SemanticLayout,
  next: SemanticLayout,
  retained = next,
  known = previous
): void {
  carryTableCaretContexts(previous, next);
  carryPages(known, next);
  // A wrapper keeps each sheet in place and adds none, so a body-only list stays body-only.
  carryBodyOnlyPages(previous.pages, next.pages);
  // w:vAlign (CT_VerticalJc, ECMA-376 Part 1 §17.6.23) can move the displayed
  // pages. The next layout still starts with the original, top-aligned pages.
  if (retained !== next) carryBodyOnlyPages(previous.pages, retained.pages);
}
