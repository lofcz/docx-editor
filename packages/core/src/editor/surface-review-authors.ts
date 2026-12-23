import { layoutFrame } from '../layout/layout-frame.ts';
import { reviewRangeIndex } from '../store/store/review-items.ts';
import type { ReviewItem, SemanticLayout } from '../layout/index.ts';
import {
  authorSlotsOf,
  NO_TRACKED_CHANGES,
  reviewAuthorsOf,
  type ReviewAuthorInfo,
  type RevisionStyles,
  type StableReviewAuthorSlots,
} from '../output/revision-presentation.ts';

interface ReviewAuthorRoster {
  layout: SemanticLayout | null;
  /** The document and the frame of the layout that the authors were read from. */
  structure: number;
  frame: object;
  items: readonly ReviewItem[] | null;
  styles: RevisionStyles | undefined;
  value: ReadonlyMap<string, number>;
  resolved: ReadonlyMap<string, ReviewAuthorInfo>;
}

export function reviewItemAuthor(item: ReviewItem): string | null {
  if (item.kind === 'comment') return item.comment.author;
  if (item.kind === 'revision') return item.author;
  return null;
}

// A text-only range shift preserves the order of reviewers. Resolve their
// current colors against the layout and host settings on every roster change.
const authorsByIndex = new WeakMap<object, ReadonlySet<string>>();
function queueAuthors(items: readonly ReviewItem[]): ReadonlySet<string> {
  const key = reviewRangeIndex(items) ?? items;
  const known = authorsByIndex.get(key);
  if (known) return known;
  const names = new Set<string>();
  for (const item of items) {
    const author = reviewItemAuthor(item);
    if (author !== null) names.add(author);
  }
  authorsByIndex.set(key, names);
  return names;
}

/** Keeps the review roster stable while releasing superseded layout graphs. */
export function createSurfaceReviewAuthors(input: {
  readonly layout: () => SemanticLayout;
  readonly items: () => readonly ReviewItem[];
  /** Whether the document holds a comment or a tracked change at all. */
  readonly reviewed: () => boolean;
  /** The session's `structureRevision`: typing adds no author. */
  readonly structure: () => number;
  readonly styles: () => RevisionStyles | undefined;
  readonly slots: StableReviewAuthorSlots;
}): { get(): ReviewAuthorRoster; releaseLayout(): void } {
  let roster: ReviewAuthorRoster | null = null;
  return {
    get() {
      const layout = input.layout();
      const styles = input.styles();
      const prior = roster;
      const structure = input.structure();
      const frame = layoutFrame(layout);
      if (prior?.frame === frame && prior.structure === structure && prior.styles === styles)
        return prior;
      const items = input.items();
      if (prior?.layout === layout && prior.items === items && prior.styles === styles)
        return prior;
      const inPages = input.reviewed() ? authorSlotsOf(layout) : NO_TRACKED_CHANGES;
      const next = input.slots.resolve(inPages, queueAuthors(items));
      const previous = prior?.value;
      const unchanged =
        previous !== undefined &&
        previous.size === next.size &&
        [...next].every(([author, slot]) => previous.get(author) === slot);
      const value = unchanged ? previous : next;
      const resolved =
        prior !== null && unchanged && prior.styles === styles
          ? prior.resolved
          : new Map(reviewAuthorsOf(value, styles).map((item) => [item.author, item]));
      roster = { layout, structure, frame, items, styles, value, resolved };
      return roster;
    },
    releaseLayout() {
      if (roster !== null) roster = { ...roster, layout: null, items: null };
    },
  };
}
