// One fact about all pages, joined up the page tree.
//
// Two versions of a layout share the nodes that no change touched, so a fact kept with its node
// is read again only for the pages that differ.

import type { SequenceNode } from '../../../store/story-index/persistent-sequence.ts';
import type { PageSums } from '../page-entry.ts';
import type { LayoutPages, SheetEntry } from './layout-pages.ts';
import type { SheetRecord } from '../layout-reader.ts';

export interface PageFact<Fact> {
  readonly empty: Fact;
  of(page: SheetRecord): Fact;
  /** Associative, with `empty` neutral. The order of the pages is kept. */
  join(left: Fact, right: Fact): Fact;
}

export function pageFold<Fact>({ empty, of, join }: PageFact<Fact>): (pages: LayoutPages) => Fact {
  type Node = SequenceNode<SheetEntry, PageSums>;
  const known = new WeakMap<object, { readonly fact: Fact }>();
  const read = (key: object, make: () => Fact): Fact => {
    let found = known.get(key);
    if (!found) known.set(key, (found = { fact: make() }));
    return found.fact;
  };
  const factOf = (node: Node): Fact =>
    read(node, () =>
      node.items
        ? node.items
            .map(({ content }) => read(content, () => of(content)))
            .reduce((left, right) => join(left, right), empty)
        : node.nodes!.map(factOf).reduce((left, right) => join(left, right), empty)
    );
  return (pages) => factOf(pages.sheets.root);
}
