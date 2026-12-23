// The block order of a story as nested persistent sequences.
//
// One sequence per container: the body, a header, a footer, a note, and inside them each table,
// row, cell and content control. A sequence has one item per child of its container, so an
// item's index is the child's index. Every node of a sequence carries the facts of the blocks
// below it (`story-facts.ts`).
//
// An index belongs to an immutable container node and is kept with it. A new version of a
// container starts from the index of the version before and replaces only the children that
// differ; an undo returns to the old node, and with it to the old index.

import {
  isContentControlContentNode,
  isContentControlWrapper,
} from '../package/content-control-nodes.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';
import { PersistentSequence, type Measure } from './persistent-sequence.ts';
import {
  joinFacts,
  markerFacts,
  NO_FACTS,
  paragraphFacts,
  type ParagraphRoles,
  type StoryFacts,
} from './story-facts.ts';

/** One child of a container. */
export interface StoryBlock {
  readonly node: OoxmlNode;
  /** Of the block with everything in it. */
  readonly facts: StoryFacts;
  /** What the block adds before its contents: a table or a control counts itself. */
  readonly own: StoryFacts;
  /** The blocks inside a table, row, cell or content control. */
  readonly content: StoryIndex | null;
}

/** The children of one container, in order. */
export interface StoryIndex {
  readonly container: OoxmlElement;
  readonly blocks: PersistentSequence<StoryBlock, StoryFacts>;
}

const MEASURE: Measure<StoryBlock, StoryFacts> = {
  empty: NO_FACTS,
  measure: (block) => block.facts,
  combine: joinFacts,
};

const TABLE: StoryFacts = Object.freeze({ ...NO_FACTS, tables: 1 });
const CONTROL: StoryFacts = Object.freeze({ ...NO_FACTS, controls: 1 });

/** The element whose children are the blocks inside `node`, or null for a block without any. */
function containerIn(node: OoxmlElement): OoxmlElement | null {
  if (node.kind === 'table' || node.kind === 'tableRow' || node.kind === 'tableCell') return node;
  if (isContentControlWrapper(node))
    return (node.children.find(isContentControlContentNode) as OoxmlElement | undefined) ?? null;
  if (
    node.kind === 'generic' &&
    node.namespaceUri === WML_NAMESPACE_URI &&
    node.localName === 'customXml'
  )
    return node;
  return null;
}

/** The story indexes of one package, for one reading of its styles and numbering. */
export class StoryIndexer {
  private readonly indexes = new WeakMap<OoxmlElement, StoryIndex>();
  private readonly blocks = new WeakMap<OoxmlNode, StoryBlock>();

  constructor(private readonly roles: ParagraphRoles) {}

  /**
   * The index of a container: a story root, or the element that holds the blocks of a block.
   * `previous` is the index of an earlier version of the same container. Without it a
   * container that is not known yet is read in full.
   */
  of(container: OoxmlElement, previous?: StoryIndex | null): StoryIndex {
    const known = this.indexes.get(container);
    if (known) return known;
    const index: StoryIndex = {
      container,
      blocks: previous
        ? this.advance(previous, container.children)
        : PersistentSequence.from(
            MEASURE,
            container.children.map((child) => this.blockOf(child))
          ),
    };
    this.indexes.set(container, index);
    return index;
  }

  private advance(
    previous: StoryIndex,
    children: readonly OoxmlNode[]
  ): PersistentSequence<StoryBlock, StoryFacts> {
    const before = previous.container.children;
    let blocks = previous.blocks;
    // Back to front, so that one splice does not move the place of the next.
    for (const change of childSplices(before, children).reverse()) {
      const earlier = new Map<string, StoryBlock>();
      for (const node of before.slice(change.from, change.to)) {
        const block = this.blocks.get(node);
        if (block?.content) earlier.set(node.id, block);
      }
      blocks = blocks.splice(
        change.from,
        change.to,
        children
          .slice(change.nextFrom, change.nextTo)
          .map((child) => this.blockOf(child, earlier.get(child.id)))
      );
    }
    return blocks;
  }

  private blockOf(node: OoxmlNode, previous?: StoryBlock): StoryBlock {
    const known = this.blocks.get(node);
    if (known) return known;
    const block = this.read(node, previous);
    this.blocks.set(node, block);
    return block;
  }

  private read(node: OoxmlNode, previous: StoryBlock | undefined): StoryBlock {
    if (node.kind === 'paragraph') {
      const facts = paragraphFacts(node, this.roles);
      return { node, facts, own: facts, content: null };
    }
    const container = node.kind === 'textValue' ? null : containerIn(node);
    if (!container || node.kind === 'textValue') {
      const facts = markerFacts(node);
      return { node, facts, own: facts, content: null };
    }
    let own = node.kind === 'table' ? TABLE : NO_FACTS;
    if (container !== node) {
      own = CONTROL;
      for (const child of node.children)
        if (child !== container) own = joinFacts(own, markerFacts(child));
    }
    const content = this.of(container, previous?.content);
    return { node, facts: joinFacts(own, content.blocks.summary), own, content };
  }
}

interface ChildSplice {
  readonly from: number;
  readonly to: number;
  readonly nextFrom: number;
  readonly nextTo: number;
}

/** The runs of children that differ between two versions of a list, in order. */
function childSplices(before: readonly OoxmlNode[], after: readonly OoxmlNode[]): ChildSplice[] {
  if (before === after) return [];
  const shorter = Math.min(before.length, after.length);
  let start = 0;
  while (start < shorter && before[start] === after[start]) start += 1;
  let tail = 0;
  while (
    tail < shorter - start &&
    before[before.length - 1 - tail] === after[after.length - 1 - tail]
  )
    tail += 1;
  const end = before.length - tail;
  const nextEnd = after.length - tail;
  if (end !== nextEnd) return [{ from: start, to: end, nextFrom: start, nextTo: nextEnd }];
  const splices: ChildSplice[] = [];
  for (let at = start; at < end; at += 1) {
    if (before[at] === after[at]) continue;
    const from = at;
    while (at < end && before[at] !== after[at]) at += 1;
    splices.push({ from, to: at, nextFrom: from, nextTo: at });
  }
  return splices;
}
