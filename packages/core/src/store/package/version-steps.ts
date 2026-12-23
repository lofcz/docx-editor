// The lists that an edit changed on its way down a part, each joined to one step.
//
// Every way to change a document ends in a new part that shares all untouched nodes with the one
// before. So the lists that differ are on the paths to the changes, and following those paths costs
// the size of the change.

import type { childSplices } from './child-edits.ts';
import type { OoxmlElement, OoxmlNode } from './ooxml-tree.ts';

type Splices = typeof childSplices;

/**
 * Ask `splicesOf` for each list of blocks that differs between two versions of an element, down to
 * the paragraphs. `commitChildSplices` makes the edits of one commit one step; `childSplices` keeps
 * the step from a state that an undo goes back to.
 */
export function relateVersions(
  before: OoxmlElement,
  after: OoxmlElement,
  splicesOf: Splices
): void {
  if (before === after || after.kind === 'paragraph') return;
  const [old, now] = [before.children, after.children];
  for (const { from, to, nextFrom, nextTo } of splicesOf(old, now)) {
    const stood = new Map<string, OoxmlNode>();
    for (let at = from; at < to; at += 1) stood.set(old[at]!.id, old[at]!);
    for (let at = nextFrom; at < nextTo; at += 1) {
      const node = now[at]!;
      const other = stood.get(node.id);
      if (node.kind === 'textValue' || !other || other.kind === 'textValue') continue;
      relateVersions(other, node, splicesOf);
    }
  }
}
