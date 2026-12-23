import { carryPages } from './flow/view/pages-of-layout.ts';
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
  known = previous
): void {
  carryTableCaretContexts(previous, next);
  carryPages(known, next);
}
