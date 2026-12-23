// The list items of a story after an edit, counted up to a little below it.
//
// An Enter in a long list gives every later item another number. The pages in view need the items
// near the edit; the others keep the ones of the last whole count until the rest of the pass counts
// them. A page can show itself as long as no item on it waits (`stands`).

import type { ResolvedListItem } from './list-resolve.ts';
import type { PageRecord } from './semantic-records.ts';
import { pageNamedParagraphs } from './story-fragments.ts';

type ListItems = ReadonlyMap<string, ResolvedListItem>;

export class NearListItems implements ListItems {
  /**
   * `counted` holds the items from the edit on, `gone` the paragraphs that lost their number.
   * `last` is the last counted paragraph and `next` the first one that waits.
   */
  constructor(
    readonly base: ListItems,
    private readonly counted: ListItems,
    private readonly gone: ReadonlySet<string>,
    private readonly last: string,
    private readonly next: string
  ) {}

  /** The paragraphs whose items can differ from those of `base`. */
  *changed(): Generator<string, void> {
    yield* this.counted.keys();
    yield* this.gone;
  }

  get(id: string): ResolvedListItem | undefined {
    const own = this.counted.get(id);
    if (own) return own;
    return this.gone.has(id) ? undefined : this.base.get(id);
  }

  has(id: string): boolean {
    return this.get(id) !== undefined;
  }

  /** No item on `pages`, the first ones of the document, waits for its number. */
  stands(pages: readonly PageRecord[]): boolean {
    for (let at = pages.length - 1; at >= 0; at -= 1) {
      const names = pageNamedParagraphs(pages[at]!);
      if (names.has(this.next)) return false;
      if (names.has(this.last)) return true;
    }
    return true;
  }

  /** In the order of the base, then the new ones. The whole count gives the order of the story. */
  *entries(): MapIterator<[string, ResolvedListItem]> {
    for (const [id, item] of this.base) {
      if (this.gone.has(id)) continue;
      yield [id, this.counted.get(id) ?? item];
    }
    for (const [id, item] of this.counted) if (!this.base.has(id)) yield [id, item];
  }

  [Symbol.iterator](): MapIterator<[string, ResolvedListItem]> {
    return this.entries();
  }

  *keys(): MapIterator<string> {
    for (const [id] of this.entries()) yield id;
  }

  *values(): MapIterator<ResolvedListItem> {
    for (const [, item] of this.entries()) yield item;
  }

  forEach(visit: (item: ResolvedListItem, id: string, items: ListItems) => void): void {
    for (const [id, item] of this.entries()) visit(item, id, this);
  }

  get size(): number {
    let size = this.base.size;
    for (const id of this.gone) if (this.base.has(id)) size -= 1;
    for (const id of this.counted.keys()) if (!this.base.has(id)) size += 1;
    return size;
  }
}

/**
 * The paragraphs whose items can differ between two versions that share the items further down,
 * or null when every one of them can.
 */
export function changedListItemIds(
  before: ListItems | undefined,
  after: ListItems | undefined
): ReadonlySet<string> | null {
  const baseOf = (items: ListItems | undefined): ListItems | undefined =>
    items instanceof NearListItems ? items.base : items;
  if (!before || baseOf(before) !== baseOf(after)) return null;
  const ids = new Set<string>();
  for (const items of [before, after])
    if (items instanceof NearListItems) for (const id of items.changed()) ids.add(id);
  return ids;
}
