// Per-block memos for canonical serialization.
//
// Canonical trees are immutable, and an edit rebuilds only the nodes on the path to what it
// changed. A paragraph object that survives an edit therefore says exactly what it said
// before, so what the save read of it can be used again by identity.
//
// The memoized blocks are paragraphs and table rows. A row carries cell properties that
// would otherwise be walked on every save, and stands for the paragraphs inside it.
//
// What a block serializes to also depends on its surroundings: the controlled prefixes
// chosen for the whole part, the namespace bindings in scope, and the inherited `xml:space`.
// Every memo stores the context it was computed in and is only reused in the same one, so a
// part whose prefix allocation moves re-serializes in full rather than reusing stale markup.
//
// The memos are weakly keyed. A block that leaves the document and every undo state takes
// its entries with it.

import type { OoxmlNode, OoxmlParagraphNode, OoxmlTableRowNode } from './ooxml-tree.ts';

/** A node that the save writes and remembers by itself. */
export type MemoizedBlock = OoxmlParagraphNode | OoxmlTableRowNode;

/** Whether `node` is a memoized block. */
export function isMemoizedBlock(node: OoxmlNode): node is MemoizedBlock {
  return node.kind === 'paragraph' || node.kind === 'tableRow';
}

/** Distinct values past this start a new table. A document has a few. */
const MAX_SHARED = 4096;

/** One object for equal keys, so that later comparisons take one step. */
class Shared<T extends object> {
  private values = new Map<string, T>();

  of(key: string, make: () => T): T {
    let value = this.values.get(key);
    if (value === undefined) {
      if (this.values.size >= MAX_SHARED) this.values = new Map();
      this.values.set(key, (value = make()));
    }
    return value;
  }
}

/** The surroundings a memo was made in. The same surroundings are the same object. */
export type BlockContext = Readonly<Record<never, never>>;

const contexts = new Shared<BlockContext>();
const bindingContexts = new WeakMap<ReadonlyMap<string, string>, BlockContext>();

const bindingsKey = (bindings: ReadonlyMap<string, string>): string =>
  [...bindings]
    .map(([prefix, uri]) => `${prefix}\u0001${uri}`)
    .sort()
    .join('\u0002');

/**
 * The context of a block below `bindings`. The serializer builds a fresh map wherever an
 * element declares namespaces, so two saves hand the same block different maps with the same
 * content. The context follows from the content.
 */
function bindingsContext(bindings: ReadonlyMap<string, string>): BlockContext {
  let context = bindingContexts.get(bindings);
  if (!context) {
    context = contexts.of(bindingsKey(bindings), () => Object.freeze({}));
    bindingContexts.set(bindings, context);
  }
  return context;
}

/** The context a block serializes in. `prefixesKey` identifies the part's prefix map. */
export function serializationContext(
  prefixesKey: string,
  bindings: ReadonlyMap<string, string>,
  preserve: boolean
): BlockContext {
  return contexts.of(`${prefixesKey}\u0003${bindingsKey(bindings)}\u0003${preserve ? 1 : 0}`, () =>
    Object.freeze({})
  );
}

/** What a block asks of the part's prefixes. Blocks with the same answer share it. */
export interface BlockPrefixNeeds {
  readonly namespaceUris: readonly string[];
  readonly aliases: readonly (readonly [prefix: string, namespaceUri: string])[];
  readonly nonEmptyUris: readonly string[];
}

const sharedNeeds = new Shared<BlockPrefixNeeds>();
const prefixNeeds = new WeakMap<
  MemoizedBlock,
  { readonly context: BlockContext; readonly needs: BlockPrefixNeeds }
>();

export function memoizedPrefixNeeds(
  block: MemoizedBlock,
  bindings: ReadonlyMap<string, string>,
  compute: () => BlockPrefixNeeds
): BlockPrefixNeeds {
  const context = bindingsContext(bindings);
  const known = prefixNeeds.get(block);
  if (known && known.context === context) return known.needs;
  const read = compute();
  const needs = sharedNeeds.of(JSON.stringify(read), () => read);
  prefixNeeds.set(block, { context, needs });
  return needs;
}
