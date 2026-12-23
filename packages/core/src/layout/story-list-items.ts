// The list items of a story, one paragraph at a time.
//
// The number of an item comes from the sums of the story index, so a reader asks for the
// paragraphs it lays out and no walk counts the ones before them. After an edit the items whose
// numbers moved come from `renumbered`, in order and at the reader's pace.

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import type { CountedItem } from '../store/story-index/document-changes.ts';
import type { ListRenumbering } from '../store/story-index/list-renumbering.ts';
import type { ListCounters } from '../store/story-index/list-state.ts';
import type { StoryIndex } from '../store/story-index/story-index.ts';
import { StoryLocator, type StoryPlace } from '../store/story-index/story-places.ts';
import { countedListItem } from './list-counters.ts';
import { paragraphListPrelude } from './list-paragraph-prelude.ts';
import {
  resolvedListItem,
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

export class StoryListItems {
  private readonly locator = new StoryLocator();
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
    const place = this.locator.placeOf(part, this.source.storyIndex(root), paragraphId);
    return place ? this.at(root, place, look) : undefined;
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
