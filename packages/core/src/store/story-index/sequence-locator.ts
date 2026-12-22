// Where an item is, by id, in the version a reader follows.
//
// A sequence answers "what is at index 4,000", not "where is this block": a node cannot point
// at its parent, because versions share it. The locator keeps the way up for ONE version. To
// follow another version it reads only the nodes that differ, so it costs what the edit cost.

import type { PersistentSequence, SequenceNode } from './persistent-sequence.ts';

const ROOT = 0;

/** Index by id for the sequence that was adopted last. Ids must be unique in a sequence. */
export class SequenceLocator<T, S> {
  private sequence: PersistentSequence<T, S> | null = null;
  private readonly leafOf = new Map<string, number>();
  private readonly parentOf = new Map<number, number>();
  private readonly nodes = new Map<number, SequenceNode<T, S>>();

  constructor(private readonly idOf: (item: T) => string) {}

  /** The sequence that `indexOf` answers for. */
  get current(): PersistentSequence<T, S> | null {
    return this.sequence;
  }

  /** Follow `next`, a later or an earlier version, or an unrelated sequence. */
  adopt(next: PersistentSequence<T, S>): void {
    if (next === this.sequence) return;
    const dropped: { readonly key: number; readonly parent: number }[] = [];
    const previous = this.sequence?.root;
    if (previous && previous.key !== next.root.key)
      dropped.push({ key: previous.key, parent: ROOT });
    this.enter(next.root, ROOT, dropped);
    // After the walk: a node that left one parent can have entered another.
    for (const { key, parent } of dropped)
      if (this.parentOf.get(key) === parent && !this.isLive(key, parent, next.root)) this.drop(key);
    this.sequence = next;
  }

  /** The item's index, or -1. */
  indexOf(id: string): number {
    let key = this.leafOf.get(id);
    if (key === undefined) return -1;
    let index = this.nodes.get(key)!.items!.findIndex((item) => this.idOf(item) === id);
    for (let parent = this.parentOf.get(key)!; parent !== ROOT;) {
      for (const child of this.nodes.get(parent)!.nodes!) {
        if (child.key === key) break;
        index += child.size;
      }
      key = parent;
      parent = this.parentOf.get(key)!;
    }
    return index;
  }

  get(id: string): T | undefined {
    const key = this.leafOf.get(id);
    if (key === undefined) return undefined;
    return this.nodes.get(key)!.items!.find((item) => this.idOf(item) === id);
  }

  private enter(
    node: SequenceNode<T, S>,
    parent: number,
    dropped: { readonly key: number; readonly parent: number }[]
  ): void {
    const { key } = node;
    const was = this.nodes.get(key);
    this.parentOf.set(key, parent);
    if (was === node) return;
    this.nodes.set(key, node);
    if (node.items) {
      const now = new Set(node.items.map(this.idOf));
      for (const item of was?.items ?? []) {
        const id = this.idOf(item);
        if (!now.has(id) && this.leafOf.get(id) === key) this.leafOf.delete(id);
      }
      for (const id of now) this.leafOf.set(id, key);
      return;
    }
    const now = new Set(node.nodes!.map((child) => child.key));
    for (const child of was?.nodes ?? [])
      if (!now.has(child.key)) dropped.push({ key: child.key, parent: key });
    for (const child of node.nodes!) this.enter(child, key, dropped);
  }

  private isLive(key: number, parent: number, root: SequenceNode<T, S>): boolean {
    if (parent === ROOT) return root.key === key;
    return this.nodes.get(parent)?.nodes?.some((child) => child.key === key) ?? false;
  }

  private drop(key: number): void {
    const node = this.nodes.get(key);
    if (!node) return;
    this.nodes.delete(key);
    this.parentOf.delete(key);
    for (const item of node.items ?? []) {
      const id = this.idOf(item);
      if (this.leafOf.get(id) === key) this.leafOf.delete(id);
    }
    for (const child of node.nodes ?? [])
      if (this.parentOf.get(child.key) === key) this.drop(child.key);
  }
}
