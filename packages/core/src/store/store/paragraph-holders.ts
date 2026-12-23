// The way up from a node to the paragraph that holds it.
//
// An edit asks many times which wrapper holds a run or a text node. A search down from the
// wrapper goes through all its content. One pass over the paragraph answers all of them.

import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';

interface Holder {
  readonly children: readonly OoxmlNode[];
}

const known = new WeakMap<Holder, ReadonlyMap<string, OoxmlElement>>();

/** The direct parent of each node below `paragraph`, by the id of the node. */
export function holdersIn(paragraph: Holder): ReadonlyMap<string, OoxmlElement> {
  let holders = known.get(paragraph);
  if (!holders) {
    const found = new Map<string, OoxmlElement>();
    const open: Holder[] = [paragraph];
    for (let holder = open.pop(); holder; holder = open.pop())
      for (const child of holder.children) {
        // Ids are unique; with a repeated one the outer node counts.
        if (!found.has(child.id)) found.set(child.id, holder as OoxmlElement);
        if (child.kind !== 'textValue') open.push(child);
      }
    known.set(paragraph, (holders = found));
  }
  return holders;
}

/** Direct element parent of one descendant within a paragraph. */
export function directParentOf(paragraph: OoxmlElement, id: string): OoxmlElement | null {
  return holdersIn(paragraph).get(id) ?? null;
}

/** Whether `container`, a node of the paragraph or the paragraph itself, is or holds `id`. */
export function isInside(paragraph: OoxmlElement, container: OoxmlNode, id: string): boolean {
  if (container.id === id) return true;
  const holders = holdersIn(paragraph);
  for (let at = holders.get(id); at; at = holders.get(at.id))
    if (at.id === container.id) return true;
  return false;
}
