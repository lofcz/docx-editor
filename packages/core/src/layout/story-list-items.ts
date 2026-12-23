// The list items of a story, one paragraph at a time.
//
// The number of an item comes from the sums of the story index, so a reader asks for the
// paragraphs it lays out and no walk counts the ones before them. After an edit the items whose
// numbers moved come one at a time, in order and at the reader's pace.
//
// A `LISTNUM` field counts on a list that the paragraphs before it name, and a field code that
// stays open takes paragraphs out of the count. The sums cannot say either (`listExceptions`).
// Such a story counts its items in a walk, again only after a change that can move a number.

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import type { CountedItem } from '../store/story-index/document-changes.ts';
import type { ListRenumbering } from '../store/story-index/list-renumbering.ts';
import type { ListCounters } from '../store/story-index/list-state.ts';
import { childSplices } from '../store/package/child-edits.ts';
import { NO_FACTS, type StoryFacts } from '../store/story-index/story-facts.ts';
import type { StoryIndex } from '../store/story-index/story-index.ts';
import { StoryLocator, type StoryPlace } from '../store/story-index/story-places.ts';
import { listCountingBlocks } from './hidden-paragraph-mark.ts';
import { countedListItem } from './list-counters.ts';
import { noteStoryBlocks, storyBlocks } from './story-roots.ts';
import { paragraphListPrelude } from './list-paragraph-prelude.ts';
import {
  resolvedListItem,
  resolveStoryListItems,
  withNumberingStyleLinks,
  type ResolvedListItem,
} from './list-resolve.ts';
import type { NumberingIndex } from './numbering-index.ts';
import type { StyleCascadeTable } from './style-cascade.ts';

/** What the items are read from. The store and the session have these methods. */
export interface ListNumberSource {
  storyIndex(root: OoxmlElement): StoryIndex;
  listCounters(root: OoxmlElement, place: StoryPlace): CountedItem | null;
  renumbered(root: OoxmlElement): ListRenumbering;
}

/** What the look of a marker depends on, besides its number. */
export interface ListItemLook {
  readonly numbering: NumberingIndex;
  readonly styles: StyleCascadeTable | undefined;
  readonly isFontAvailable: ((family: string) => boolean) | undefined;
}

interface KnownItem {
  readonly linked: NumberingIndex;
  readonly look: Omit<ListItemLook, 'numbering'>;
  readonly counters: ListCounters;
  readonly item: ResolvedListItem;
}

/** The items of a story with `listExceptions`, counted in one walk. */
interface WalkedItems {
  readonly story: StoryIndex;
  readonly look: ListItemLook;
  readonly items: ReadonlyMap<string, ResolvedListItem>;
}

/** An item whose number an edit moved. */
export interface MovedListItem {
  readonly paragraphId: string;
  readonly item: ResolvedListItem | undefined;
}

export class StoryListItems {
  private readonly locator = new StoryLocator();
  private readonly walks = new Map<string, WalkedItems>();
  /** What is left to tell of a walked story, by its root. */
  private readonly moved = new Map<string, MovedListItem[]>();
  /** A paragraph with the same number and look keeps its item, so readers compare by identity. */
  private readonly known = new WeakMap<OoxmlElement, KnownItem>();

  constructor(private readonly source: ListNumberSource) {}

  /** The item of a paragraph in the story of `root`; undefined for one that shows no number. */
  get(
    part: OoxmlPart,
    root: OoxmlElement,
    paragraphId: string,
    look: ListItemLook
  ): ResolvedListItem | undefined {
    const walked = this.walked(part, root, look);
    if (walked) return walked.get(paragraphId);
    const place = this.locator.placeOf(part, this.source.storyIndex(root), paragraphId);
    return place ? this.at(root, place, look) : undefined;
  }

  /**
   * All items of a story that has to be walked, with what its `LISTNUM` fields show
   * (`list-resolve-listnum.ts`); null for every other story.
   */
  walked(
    part: OoxmlPart,
    root: OoxmlElement,
    look: ListItemLook
  ): ReadonlyMap<string, ResolvedListItem> | null {
    const story = this.source.storyIndex(root);
    const last = this.walks.get(root.id);
    if (story.blocks.summary.listExceptions === 0) {
      if (last) this.walks.delete(root.id);
      return null;
    }
    const sameLook =
      last?.look.numbering === look.numbering &&
      last.look.styles === look.styles &&
      last.look.isFontAvailable === look.isFontAvailable;
    if (last && sameLook && (last.story === story || !movesNumbers(last.story, story))) {
      if (last.story !== story) this.walks.set(root.id, { ...last, story });
      return last.items;
    }
    const blocks =
      root.kind === 'note'
        ? noteStoryBlocks(root)
        : storyBlocks(part, 'all-markup', undefined, look.styles, look.numbering);
    const items = resolveStoryListItems(
      listCountingBlocks(blocks),
      look.numbering,
      look.styles,
      look.isFontAvailable
    );
    if (last) this.tellMoved(root.id, last.items, items);
    this.walks.set(root.id, { story, look, items });
    return items;
  }

  private tellMoved(
    story: string,
    before: ReadonlyMap<string, ResolvedListItem>,
    after: ReadonlyMap<string, ResolvedListItem>
  ): void {
    const moved = new Map(this.moved.get(story)?.map((each) => [each.paragraphId, each.item]));
    for (const [id, item] of after)
      if (before.get(id)?.cacheToken !== item.cacheToken) moved.set(id, item);
    for (const id of before.keys()) if (!after.has(id)) moved.set(id, undefined);
    this.moved.set(
      story,
      [...moved].map(([paragraphId, item]) => ({ paragraphId, item }))
    );
  }

  /** The next item whose number the last edits can have moved; null when all are told. */
  nextMoved(part: OoxmlPart, root: OoxmlElement, look: ListItemLook): MovedListItem | null {
    if (this.walked(part, root, look)) return this.moved.get(root.id)?.shift() ?? null;
    const next = this.source.renumbered(root).next();
    if (!next) return null;
    const { node } = next.place.block;
    const item = this.itemOf(node as OoxmlElement, next.counters, look);
    return { paragraphId: node.id, item };
  }

  /** The same for a place that is known. */
  at(root: OoxmlElement, place: StoryPlace, look: ListItemLook): ResolvedListItem | undefined {
    const paragraph = place.block.node;
    const counted = this.source.listCounters(root, place);
    return counted && paragraph.kind === 'paragraph'
      ? this.itemOf(paragraph, counted.counters, look)
      : undefined;
  }

  private itemOf(
    paragraph: OoxmlElement,
    counters: ListCounters,
    look: ListItemLook
  ): ResolvedListItem | undefined {
    const linked = withNumberingStyleLinks(look.numbering, look.styles);
    const known = this.known.get(paragraph);
    if (
      known?.linked === linked &&
      known.look.styles === look.styles &&
      known.look.isFontAvailable === look.isFontAvailable &&
      known.counters.every((value, level) => value === counters[level])
    )
      return known.item;
    const prelude = paragraphListPrelude(paragraph, look.styles);
    const { numPr } = prelude;
    const counted = numPr && countedListItem(linked, numPr.numId, numPr.ilvl, counters);
    if (!counted) return undefined;
    const item = resolvedListItem(
      paragraph,
      prelude,
      counted,
      linked,
      look.styles,
      look.isFontAvailable
    );
    this.known.set(paragraph, { linked, look, counters, item });
    return item;
  }
}

/** Whether the blocks that differ between two versions of a story can move a list number. */
function movesNumbers(earlier: StoryIndex, story: StoryIndex): boolean {
  const splices = childSplices(earlier.container.children, story.container.children);
  const counts = ({ lists, headings, listExceptions }: StoryFacts): boolean =>
    lists !== NO_FACTS.lists || headings > 0 || listExceptions > 0;
  return splices.some(
    ({ from, to, nextFrom, nextTo }) =>
      counts(earlier.blocks.sum(from, to)) || counts(story.blocks.sum(nextFrom, nextTo))
  );
}
