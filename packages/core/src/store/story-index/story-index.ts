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
import { childSplices } from '../package/child-edits.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';
import { PersistentSequence, type Measure } from './persistent-sequence.ts';
import {
  joinFacts,
  markerFacts,
  NO_FACTS,
  paragraphFacts,
  usesAny,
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
  /**
   * The block as it is by itself, when what stands above it changes its facts: the paragraphs of
   * a cell that continues a vertical merge (`w:vMerge`, ECMA-376 Part 1, 17.4.84) count in no list.
   */
  readonly alone?: StoryBlock;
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
export function containerIn(node: OoxmlElement): OoxmlElement | null {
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
  private readonly continued = new WeakMap<
    StoryBlock,
    { readonly key: string; readonly block: StoryBlock }
  >();

  constructor(readonly roles: ParagraphRoles) {}

  /**
   * `index`, made under other roles, for the roles of this indexer: the paragraphs that use one
   * of `changed` are read again, and everything else is taken over.
   */
  adopt(index: StoryIndex, changed: ReadonlySet<number>): StoryIndex {
    let blocks = index.blocks;
    for (const { index: at, item } of index.blocks.select((facts) => usesAny(facts, changed))) {
      const alone = this.adoptBlock(item.alone ?? item, changed);
      this.blocks.set(item.node, alone);
      const block = item.alone ? this.inPlace(alone, index.container.children, at) : alone;
      blocks = blocks.replace(at, block);
    }
    const adopted: StoryIndex = { container: index.container, blocks };
    this.indexes.set(index.container, adopted);
    return adopted;
  }

  private adoptBlock(block: StoryBlock, changed: ReadonlySet<number>): StoryBlock {
    if (!block.content) return this.read(block.node, undefined);
    return withContent(block, this.adopt(block.content, changed));
  }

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
        ? this.advance(previous, container)
        : PersistentSequence.from(
            MEASURE,
            container.children.map((child, at) =>
              this.inPlace(this.blockOf(child), container.children, at)
            )
          ),
    };
    this.indexes.set(container, index);
    return index;
  }

  private advance(
    previous: StoryIndex,
    { children, kind }: OoxmlElement
  ): PersistentSequence<StoryBlock, StoryFacts> {
    const before = previous.container.children;
    let blocks = previous.blocks;
    const splices = childSplices(before, children);
    // Back to front, so that one splice does not move the place of the next.
    for (let last = splices.length - 1; last >= 0; last -= 1) {
      const change = splices[last]!;
      const earlier = new Map<string, StoryBlock>();
      for (let at = change.from; at < change.to; at += 1) {
        const block = previous.blocks.get(at)!;
        if (block.content) earlier.set(block.node.id, block.alone ?? block);
      }
      blocks = blocks.splice(
        change.from,
        change.to,
        children
          .slice(change.nextFrom, change.nextTo)
          .map((child, at) =>
            this.inPlace(this.blockOf(child, earlier.get(child.id)), children, change.nextFrom + at)
          )
      );
      // The row below a changed one can continue another merge than before. Bookmarks can stand
      // between the two.
      if (kind !== 'table') continue;
      let nextRow = change.nextTo;
      while (nextRow < children.length && children[nextRow]!.kind !== 'tableRow') nextRow += 1;
      if (nextRow === children.length) continue;
      const at = change.from + nextRow - change.nextFrom;
      const below = blocks.get(at)!;
      const block = this.inPlace(below.alone ?? below, children, nextRow);
      if (block !== below) blocks = blocks.replace(at, block);
    }
    return blocks;
  }

  /** `block` where it stands: a table row without the list items of its continued cells. */
  private inPlace(block: StoryBlock, siblings: readonly OoxmlNode[], at: number): StoryBlock {
    const row = block.node;
    if (row.kind !== 'tableRow' || !block.content || block.facts.lists === NO_FACTS.lists)
      return block;
    let above = at - 1;
    while (above >= 0 && siblings[above]!.kind !== 'tableRow') above -= 1;
    const cells = this.roles.continuedCells(row, above < 0 ? null : siblings[above]!);
    if (cells.size === 0) return block;
    const key = [...cells].join(' ');
    const known = this.continued.get(block);
    if (known?.key === key) return known.block;
    let blocks = block.content.blocks;
    row.children.forEach((cell, index) => {
      if (!cells.has(cell.id)) return;
      const counted = blocks.get(index)!;
      const facts = {
        ...counted.facts,
        lists: NO_FACTS.lists,
        listRestarts: NO_FACTS.listRestarts,
      };
      blocks = blocks.replace(index, { ...counted, facts, alone: counted });
    });
    const placed = { ...withContent(block, { container: row, blocks }), alone: block };
    this.continued.set(block, { key, block: placed });
    return placed;
  }

  /** A block with its facts. */
  block(node: OoxmlNode): StoryBlock {
    return this.blockOf(node);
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
    const own = this.ownFacts(node, container);
    const content = this.of(container, previous?.content);
    return { node, facts: joinFacts(own, content.blocks.summary), own, content };
  }

  /**
   * What a block with a container says by itself, without the blocks in the container. Does not
   * read them: their index has to follow from the one before.
   */
  own(node: OoxmlElement, container: OoxmlElement): StoryFacts {
    return this.blocks.get(node)?.own ?? this.ownFacts(node, container);
  }

  private ownFacts(node: OoxmlElement, container: OoxmlElement): StoryFacts {
    let own = node.kind === 'table' ? TABLE : NO_FACTS;
    if (container !== node) {
      own = CONTROL;
      for (const child of node.children)
        if (child !== container) own = joinFacts(own, markerFacts(child));
    }
    // A row in a control does not see the row above the control (`listExceptions`).
    if (container.kind !== 'table' && container.children.some((row) => this.continues(row)))
      own = joinFacts(own, { ...NO_FACTS, listExceptions: 1 });
    return own;
  }

  private continues(row: OoxmlNode): boolean {
    return row.kind === 'tableRow' && this.roles.continuedCells(row, undefined).size > 0;
  }
}

const withContent = (block: StoryBlock, content: StoryIndex): StoryBlock => ({
  ...block,
  content,
  facts: joinFacts(block.own, content.blocks.summary),
});
