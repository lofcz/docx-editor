// Places in a story: a block by id, or the first block at which a sum is reached.
//
// Both answers are paths through the nested indexes, from the story to the block, so they cost
// the depth of the place and not the length of the story.

import { findNode, parentNodeOf } from '../package/ooxml-edit.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import type { PersistentSequence } from './persistent-sequence.ts';
import { SequenceLocator } from './sequence-locator.ts';
import { joinFacts, NO_FACTS, type StoryFacts } from './story-facts.ts';
import type { StoryBlock, StoryIndex } from './story-index.ts';

/** A block with the way to it, outermost container first. */
export interface StoryPlace {
  readonly block: StoryBlock;
  readonly path: readonly { readonly index: StoryIndex; readonly at: number }[];
}

/** Whether a place is in a cell that continues a vertical merge, where nothing counts. */
export const isContinued = ({ path }: StoryPlace): boolean =>
  path.some(
    ({ index, at }) =>
      index.container.kind === 'tableRow' && index.blocks.get(at)!.alone !== undefined
  );

/** The facts of everything before a place, with the containers around it counted. */
export function factsBefore(place: StoryPlace): StoryFacts {
  let facts = NO_FACTS;
  place.path.forEach(({ index, at }, depth) => {
    facts = joinFacts(facts, index.blocks.before(at));
    if (depth < place.path.length - 1) facts = joinFacts(facts, index.blocks.get(at)!.own);
  });
  return facts;
}

/**
 * The facts from one place to a later one, both included. Containers around `from` are not.
 * `to` can be a container that holds `from`: then up to its end.
 */
export function factsBetween(from: StoryPlace, to: StoryPlace): StoryFacts {
  let depth = 0;
  while (from.path[depth] && from.path[depth]!.at === to.path[depth]?.at) depth += 1;
  if (!from.path[depth]) return from.block.facts;
  const inside = !to.path[depth];
  let facts = from.block.facts;
  for (let at = from.path.length - 1; at > (inside ? depth - 1 : depth); at -= 1) {
    const { index, at: child } = from.path[at]!;
    facts = joinFacts(facts, index.blocks.sum(child + 1, index.blocks.size));
  }
  if (inside) return facts;
  const shared = to.path[depth]!;
  facts = joinFacts(facts, shared.index.blocks.sum(from.path[depth]!.at + 1, shared.at));
  for (let at = depth; at < to.path.length - 1; at += 1) {
    const { index, at: child } = to.path[at]!;
    const inside = to.path[at + 1]!;
    facts = joinFacts(facts, index.blocks.get(child)!.own);
    facts = joinFacts(facts, inside.index.blocks.before(inside.at));
  }
  return joinFacts(facts, to.block.facts);
}

/**
 * The first block at which `reached` holds for the facts of the story up to and including it.
 * A table or a control is the answer itself when its own part reaches the sum.
 */
export function findPlace(
  story: StoryIndex,
  reached: (facts: StoryFacts) => boolean
): StoryPlace | null {
  const path: { readonly index: StoryIndex; readonly at: number }[] = [];
  let index = story;
  let before = NO_FACTS;
  for (;;) {
    const outside = before;
    const found = index.blocks.find((facts) => reached(joinFacts(outside, facts)));
    if (!found) return null;
    const { item: block, index: at } = found;
    path.push({ index, at });
    before = joinFacts(joinFacts(before, found.before), block.own);
    if (!block.content || reached(before)) return { block, path };
    index = block.content;
  }
}

/** Every leaf block whose facts hold `holds`, in order. Runs without one are not read. */
export function* selectBlocks(
  story: StoryIndex,
  holds: (facts: StoryFacts) => boolean
): Generator<StoryBlock, void> {
  for (const { item } of story.blocks.select(holds)) {
    if (item.content) {
      if (holds(item.own)) yield item;
      yield* selectBlocks(item.content, holds);
    } else yield item;
  }
}

/** Containers whose block places are kept. A reader works in a few of them at a time. */
const MAX_FOLLOWED_CONTAINERS = 64;

/** Finds blocks by id in the version it is asked about. */
export class StoryLocator {
  private readonly locators = new Map<string, SequenceLocator<StoryBlock, StoryFacts>>();

  /** The place of a block, or of the block that holds a node inside it; null outside `story`. */
  placeOf(part: OoxmlPart, story: StoryIndex, id: string): StoryPlace | null {
    const chain: OoxmlNode[] = [];
    for (let node = findNode(part, id); node; node = parentNodeOf(part, node.id)) {
      if (node === story.container) break;
      chain.push(node);
      if (node === part.root) return null;
    }
    if (chain.length === 0) return null;
    const path: { readonly index: StoryIndex; readonly at: number }[] = [];
    let block: StoryBlock | undefined;
    let index: StoryIndex | null = story;
    for (const node of chain.reverse()) {
      // A control holds its blocks one element deeper, in its `w:sdtContent`.
      if (index?.container === node) continue;
      if (!index) break;
      const at = this.locator(index.container.id, index.blocks).indexOf(node.id);
      if (at < 0) break;
      path.push({ index, at });
      block = index.blocks.get(at)!;
      index = block.content;
    }
    return block ? { block, path } : null;
  }

  private locator(
    container: string,
    blocks: PersistentSequence<StoryBlock, StoryFacts>
  ): SequenceLocator<StoryBlock, StoryFacts> {
    let locator = this.locators.get(container);
    if (locator) this.locators.delete(container);
    else locator = new SequenceLocator((block) => block.node.id);
    // Used last, so dropped last.
    this.locators.set(container, locator);
    if (this.locators.size > MAX_FOLLOWED_CONTAINERS)
      this.locators.delete(this.locators.keys().next().value!);
    locator.adopt(blocks);
    return locator;
  }
}
