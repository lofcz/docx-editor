// Where a review card sits beside the page.
//
// One index per layout, covering every story a card can be anchored in: the body, the
// headers and footers, and the notes. Split out of the editor facade because it is pure over
// a published layout — it reads records and returns geometry, and nothing about it needs the
// editor's state.
//
// The recurring subtlety is that a fragment answers for more than the paragraph it is named
// after. A resolved display mode publishes a merged run as ONE fragment under the survivor's
// identity, so a card anchored in an absorbed member has no fragment of its own. Registering
// only `fragment.paragraphId` left those cards with no geometry, and the rail drops a card it
// cannot place.

import {
  paragraphFragmentsOfBlocks,
  type ReviewParagraphAnchor,
  type SemanticLayout,
} from '@docx-editor.dev/core/layout';
import {
  collectReviewAnchors,
  joinedReviewAnchor,
  reviewAnchorParts,
} from '../layout/review-anchor-pages.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import { bodyReviewAnchors } from '../layout/body-review-anchors.ts';
import { textboxOnlyLayout } from './textbox-presence-layout.ts';
import { fragmentParagraphs } from '../layout/line-segments.ts';

type Anchor = ReviewParagraphAnchor;

/** The anchor of a body paragraph, from the pages that name it. */
function bodyAnchor(
  layout: SemanticLayout,
  named: readonly number[],
  id: string
): Anchor | undefined {
  return joined(named.map((index) => bodyReviewAnchors(layout.pages[index]!).get(id)));
}

// A prospective w:commentRangeStart (CT_MarkupRange, ECMA-376 Part 1
// §17.13.4.4) needs only one anchor. Only other stories need the full lookup.
export function selectionReviewAnchor(
  layout: SemanticLayout,
  id: string,
  indexOf: ReturnType<typeof createAnchorIndex>
): ReviewParagraphAnchor | undefined {
  return bodyAnchor(layout, pagesOf(layout).indexesNaming(id), id) ?? indexOf(layout).get(id);
}

/**
 * Paragraph anchors for every story on a layout, memoized on the layout OBJECT.
 *
 * A published layout is immutable, so the index is valid for exactly as long as that object
 * is the current one, and a new revision brings a new one.
 */

export function createAnchorIndex(
  hostOf?: (paragraphId: string) => string | null
): (layout: SemanticLayout) => ReadonlyMap<string, ReviewParagraphAnchor> {
  const index = createStoryAnchorIndex();
  if (!hostOf) return index;
  const boxIndex = createStoryAnchorIndex();
  const views = new WeakMap<ReadonlyMap<string, ReviewParagraphAnchor>, TextboxHostAnchors>();
  return (layout) => {
    const stories = index(layout);
    let view = views.get(stories);
    if (!view) {
      const boxes = () => boxIndex(textboxOnlyLayout(layout));
      views.set(stories, (view = new TextboxHostAnchors(stories, boxes, hostOf)));
    }
    return view;
  };
}

/**
 * The story anchors, answering for a text box paragraph too. Box text is laid out inside its
 * drawing, never in a story's fragments, so a card on it and the comment affordance over it
 * had no geometry and the rail could not place them. A box paragraph answers with its own
 * lines, from the box paragraphs laid out on each page, so its card sits level with its text; a
 * box with no such lines answers with the top of the paragraph it rides in. Only a miss
 * builds either, so ordinary paragraphs cost what they always did.
 */
class TextboxHostAnchors implements ReadonlyMap<string, ReviewParagraphAnchor> {
  readonly [Symbol.toStringTag] = 'Map';
  private readonly hosted = new Map<string, ReviewParagraphAnchor | null>();

  constructor(
    private readonly stories: ReadonlyMap<string, ReviewParagraphAnchor>,
    private readonly boxes: () => ReadonlyMap<string, ReviewParagraphAnchor>,
    private readonly hostOf: (paragraphId: string) => string | null
  ) {}

  get(paragraphId: string): ReviewParagraphAnchor | undefined {
    const own = this.stories.get(paragraphId);
    if (own) return own;
    let hosted = this.hosted.get(paragraphId);
    if (hosted === undefined) {
      // The box's own lines first: a box paragraph laid out on a page needs no tree walk.
      const boxed = this.boxes().get(paragraphId);
      if (boxed) {
        this.hosted.set(paragraphId, boxed);
        return boxed;
      }
      const hostId = this.hostOf(paragraphId);
      const host = hostId === null ? undefined : this.stories.get(hostId);
      // Without lines: the host's lines count offsets in the host, not in the box.
      hosted = host
        ? { pageIndex: host.pageIndex, contentY: host.contentY, fragmentY: host.fragmentY }
        : null;
      this.hosted.set(paragraphId, hosted);
    }
    return hosted ?? undefined;
  }

  has(paragraphId: string): boolean {
    return this.get(paragraphId) !== undefined;
  }

  get size(): number {
    return this.stories.size;
  }

  forEach(
    callback: (
      value: ReviewParagraphAnchor,
      key: string,
      map: ReadonlyMap<string, ReviewParagraphAnchor>
    ) => void,
    thisArg?: unknown
  ): void {
    this.stories.forEach((value, key) => callback.call(thisArg, value, key, this));
  }

  entries() {
    return this.stories.entries();
  }

  keys() {
    return this.stories.keys();
  }

  values() {
    return this.stories.values();
  }

  [Symbol.iterator]() {
    return this.stories[Symbol.iterator]();
  }
}

const joins = new WeakMap<Anchor, Anchor>();

/** One anchor for the parts of a paragraph on its pages, the same for the same parts. */
function joined(found: readonly (Anchor | undefined)[]): Anchor | undefined {
  const parts = found.filter((part) => part !== undefined);
  const first = parts[0];
  if (parts.length < 2) return first;
  const known = joins.get(first!);
  const same = known && reviewAnchorParts(known);
  if (same?.length === parts.length && same.every((part, at) => part === parts[at])) return known;
  const anchor = joinedReviewAnchor(parts);
  joins.set(first!, anchor);
  return anchor;
}

/**
 * The anchors of one layout. A card asks for its own paragraph, which costs the pages that name
 * it, so an edit costs nothing for the paragraphs that nobody asks for. Only a caller that goes
 * through all anchors reads all pages.
 */
class LayoutAnchors implements ReadonlyMap<string, Anchor> {
  readonly [Symbol.toStringTag] = 'Map';
  private readonly found = new Map<string, Anchor | undefined>();
  private complete: ReadonlyMap<string, Anchor> | null = null;

  constructor(private readonly layout: SemanticLayout) {}

  get(id: string): Anchor | undefined {
    if (this.found.has(id)) return this.found.get(id);
    const anchor = this.read(id);
    this.found.set(id, anchor);
    return anchor;
  }

  private read(id: string): Anchor | undefined {
    const { layout } = this;
    const named = pagesOf(layout).indexesNaming(id);
    if (named.length === 0) return undefined;
    // A paragraph stands in one story. A header repeats, and its first page is the one that counts.
    const first = otherStoryAnchors(layout.pages[named[0]!]!);
    if (first.furniture.has(id) && !bodyReviewAnchors(layout.pages[named[0]!]!).has(id))
      return first.furniture.get(id);
    return (
      bodyAnchor(layout, named, id) ??
      named
        .map((index) => otherStoryAnchors(layout.pages[index]!).furniture.get(id))
        .find((anchor) => anchor !== undefined) ??
      joined(named.map((index) => otherStoryAnchors(layout.pages[index]!).notes.get(id)))
    );
  }

  private all(): ReadonlyMap<string, Anchor> {
    if (this.complete) return this.complete;
    const { pages } = this.layout;
    const all = collectReviewAnchors(pages, bodyReviewAnchors);
    for (const page of pages)
      for (const [id, anchor] of otherStoryAnchors(page).furniture)
        if (!all.has(id)) all.set(id, anchor);
    for (const [id, anchor] of collectReviewAnchors(pages, (page) => otherStoryAnchors(page).notes))
      if (!all.has(id)) all.set(id, anchor);
    return (this.complete = all);
  }

  has(id: string): boolean {
    return this.get(id) !== undefined;
  }

  get size(): number {
    return this.all().size;
  }

  forEach(
    callback: (value: Anchor, key: string, map: ReadonlyMap<string, Anchor>) => void,
    thisArg?: unknown
  ): void {
    this.all().forEach((value, key) => callback.call(thisArg, value, key, this));
  }

  entries() {
    return this.all().entries();
  }

  keys() {
    return this.all().keys();
  }

  values() {
    return this.all().values();
  }

  [Symbol.iterator]() {
    return this.all()[Symbol.iterator]();
  }
}

function createStoryAnchorIndex(): (layout: SemanticLayout) => ReadonlyMap<string, Anchor> {
  const cache = new WeakMap<SemanticLayout, LayoutAnchors>();
  return (layout) => {
    let anchors = cache.get(layout);
    if (!anchors) cache.set(layout, (anchors = new LayoutAnchors(layout)));
    return anchors;
  };
}

type Anchors = ReadonlyMap<string, Anchor>;
const otherAnchors = new WeakMap<
  SemanticLayout['pages'][number],
  { furniture: Anchors; notes: Anchors }
>();

/** Headers and footers repeat. A paragraph in a footnote or endnote (CT_FtnEdn,
 * ECMA-376 Part 1, 17.11.10 and 17.11.2) can continue on a different page. */
function otherStoryAnchors(page: SemanticLayout['pages'][number]) {
  const known = otherAnchors.get(page);
  if (known) return known;
  const furniture = new Map<string, ReviewParagraphAnchor>();
  const notes = new Map<string, ReviewParagraphAnchor>();
  for (const story of [page.header, page.footer]) {
    if (story) register(furniture, story.fragments, page.index, story.box.y);
  }
  for (const area of [page.footnotes, page.endnotes]) {
    if (!area) continue;
    for (const note of area.notes) register(notes, note.fragments, page.index, note.box.y);
  }
  const anchors = { furniture, notes };
  otherAnchors.set(page, anchors);
  return anchors;
}

function register(
  index: Map<string, ReviewParagraphAnchor>,
  fragments: Parameters<typeof paragraphFragmentsOfBlocks>[0],
  pageIndex: number,
  contentY: number
): void {
  for (const fragment of paragraphFragmentsOfBlocks(fragments)) {
    for (const paragraphId of fragmentParagraphs(fragment)) {
      if (index.has(paragraphId)) continue;
      index.set(paragraphId, {
        pageIndex,
        contentY,
        fragmentY: fragment.box.y,
        ...(fragment.lines ? { lines: fragment.lines } : {}),
      });
    }
  }
}
