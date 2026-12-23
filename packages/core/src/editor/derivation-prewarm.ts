// The store derivations that a structural edit reads, made while the writer rests.
//
// The first Enter or Backspace after a document opens pays a one-time population of the
// per-subtree memos behind `usedParaIds`, the deep paragraph order and the revision-site
// walk — on a very large document that is a visible hitch on exactly the first structural
// keystroke. Every one of those derivations is a pure function of the opened tree, so
// running them once after the first paint, at rest, moves the population off the
// keystroke without changing any answer: the memos are keyed on immutable nodes, so a
// pre-warmed entry can never be stale — an edit publishes new nodes and misses naturally.

import { usedParaIds } from '../store/package/para-id.ts';
import { deepParagraphOrderOfPart } from '../store/store/review-reads.ts';
import { collectRevisionSites } from '../store/store/tree-op-revisions.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { WriterRest } from './writer-rest.ts';

/** One derivation per step, so no single warm chunk exceeds the largest derivation. */
export function createDerivationPrewarmSteps(part: () => OoxmlPart): readonly (() => void)[] {
  return [
    () => void usedParaIds(part().root),
    () => void deepParagraphOrderOfPart(part()),
    () => void collectRevisionSites(part()),
  ];
}

/**
 * Run the steps in turn while the writer rests, until `shouldRun` says no. Returns the cancel. A
 * failing derivation would fail identically, but where the user sees it, on the first structural
 * edit, so here the warm only forfeits its head start.
 */
export function prewarmDerivations(
  rest: Pick<WriterRest, 'workAtRest'>,
  steps: readonly (() => void)[],
  shouldRun: () => boolean
): () => void {
  let index = 0;
  return rest.workAtRest(() => {
    const step = shouldRun() ? steps[index] : undefined;
    if (!step) return true;
    index += 1;
    try {
      step();
    } catch {
      return true;
    }
    return index === steps.length;
  });
}
