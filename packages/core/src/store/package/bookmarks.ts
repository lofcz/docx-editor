// The bookmark index: every `w:bookmarkStart` name, and the paragraph position it marks.
//
// This is what an internal hyperlink's `w:anchor` resolves through. It is built from the
// TREE — paragraph node id plus UTF-16 offset — never from the DOM, because the paragraph a
// cross-document jump targets is normally on a virtualized page with no DOM at all. A
// bookmark index built by querying elements would resolve exactly the jumps that did not need
// it and fail every one that did.
//
// Names come out of the file, so the index is bounded: a document can declare as many
// bookmarks as it likes, and a lookup structure built from attacker input gets a cap like
// every other one.

import {
  isInlineRunContainer,
  MAX_INLINE_CONTAINER_DEPTH,
  WML_NAMESPACE_URI,
} from './ooxml-shared.ts';
import { contentControlContentOf, isContentControl } from './content-control-walk.ts';
import type { OoxmlNode, OoxmlParagraphNode, OoxmlPart } from './ooxml-tree.ts';
import { paragraphOffsetIndex } from '../store/tree-op-segments.ts';

/** The usual application limit is 40 characters; this is the fail-closed bound, not a fidelity claim. */
const MAX_BOOKMARK_NAME_LENGTH = 256;

/** Ceiling on indexed anchors. Beyond it the extra names simply do not resolve. */
const MAX_BOOKMARKS = 10_000;

/**
 * The standard scratch bookmark, present in most documents and never a jump target: it marks
 * where the caret was when the file was last saved.
 */
const GO_BACK = '_GoBack';

/** One bookmark's name and the range its marker pair currently encloses. */
export interface BookmarkAnchor {
  readonly name: string;
  /** Canonical node id of the paragraph the marker sits in. */
  readonly paragraphId: string;
  /** UTF-16 offset within that paragraph, in `paragraphTextOf`'s vocabulary. */
  readonly offset: number;
}

/** Bookmarks by name. A name the document declares twice resolves to the first in order. */
export type BookmarkIndex = ReadonlyMap<string, BookmarkAnchor>;

function attributeValue(node: OoxmlNode, localName: string): string | undefined {
  if (node.kind === 'textValue') return undefined;
  for (const attribute of node.attributes) {
    if (attribute.namespaceUri === WML_NAMESPACE_URI && attribute.localName === localName) {
      return attribute.value;
    }
  }
  return undefined;
}

const NO_BOOKMARKS: readonly BookmarkAnchor[] = Object.freeze([]);
const subtreeBookmarks = new WeakMap<OoxmlNode, readonly BookmarkAnchor[]>();
const partBookmarkIndexes = new WeakMap<OoxmlPart, BookmarkIndex>();

function scanParagraphBookmarks(paragraph: OoxmlParagraphNode): readonly BookmarkAnchor[] {
  const cached = subtreeBookmarks.get(paragraph);
  if (cached !== undefined) return cached;
  let found: BookmarkAnchor[] | null = null;
  // Paragraphs without bookmark starts need no retained offset index.
  let offsets: ReturnType<typeof paragraphOffsetIndex> | undefined;
  const walkInline = (child: OoxmlNode, depth: number): void => {
    if (depth >= MAX_INLINE_CONTAINER_DEPTH) return;
    if (child.kind === 'bookmarkStart') {
      const name = attributeValue(child, 'name');
      const span = (offsets ??= paragraphOffsetIndex(paragraph)).spanOf(child);
      if (
        span !== null &&
        name !== undefined &&
        name.length > 0 &&
        name.length <= MAX_BOOKMARK_NAME_LENGTH &&
        name !== GO_BACK
      ) {
        (found ??= []).push({ name, paragraphId: paragraph.id, offset: span.start });
      }
      return;
    }
    if (child.kind === 'run') return;
    // A link's markers sit at real positions inside it, so the walk descends rather than
    // charging the whole link's width before looking.
    if (isInlineRunContainer(child)) {
      for (let i = 0; i < child.children.length; i += 1) walkInline(child.children[i]!, depth + 1);
      return;
    }
    if (isContentControl(child)) {
      const content = contentControlContentOf(child);
      if (content) {
        for (let i = 0; i < content.length; i += 1) walkInline(content[i]!, depth + 1);
      }
    }
  };
  for (let i = 0; i < paragraph.children.length; i += 1) walkInline(paragraph.children[i]!, 0);
  const result = found === null ? NO_BOOKMARKS : Object.freeze(found);
  subtreeBookmarks.set(paragraph, result);
  return result;
}

/**
 * Build `name -> position` for every bookmark start in a part, in document order.
 *
 * FIRST IN DOCUMENT ORDER WINS on a duplicate name. A repeated bookmark name reads as
 * the same bookmark and a jump goes to the first, and the alternative — last-wins — makes a jump
 * target move when an edit far away happens to duplicate a name.
 *
 * The offset is measured the way the ops measure: text of the runs before the marker inside
 * its own paragraph, hyperlink runs included, so the position a jump places the caret at is a
 * position `setSelection` accepts.
 */
export function buildBookmarkIndex(part: OoxmlPart): BookmarkIndex {
  const cachedPart = partBookmarkIndexes.get(part);
  if (cachedPart !== undefined) return cachedPart;
  const index = new Map<string, BookmarkAnchor>();

  const addAnchor = (anchor: BookmarkAnchor): void => {
    if (index.size < MAX_BOOKMARKS && !index.has(anchor.name)) {
      index.set(anchor.name, anchor);
    }
  };

  const walk = (node: OoxmlNode): void => {
    if (node.kind === 'textValue' || index.size >= MAX_BOOKMARKS) return;
    if (node.kind === 'paragraph') {
      const anchors = scanParagraphBookmarks(node);
      for (let i = 0; i < anchors.length; i += 1) addAnchor(anchors[i]!);
      return;
    }
    const memoizable = node.kind === 'table' || node.kind === 'tableRow';
    if (memoizable) {
      const cached = subtreeBookmarks.get(node);
      if (cached !== undefined) {
        for (let i = 0; i < cached.length; i += 1) addAnchor(cached[i]!);
        return;
      }
      const collected: BookmarkAnchor[] = [];
      const collectSubtree = (inner: OoxmlNode): void => {
        if (inner.kind === 'textValue') return;
        if (inner.kind === 'paragraph') {
          const anchors = scanParagraphBookmarks(inner);
          for (let i = 0; i < anchors.length; i += 1) collected.push(anchors[i]!);
          return;
        }
        for (let i = 0; i < inner.children.length; i += 1) collectSubtree(inner.children[i]!);
      };
      for (let i = 0; i < node.children.length; i += 1) collectSubtree(node.children[i]!);
      const frozen = collected.length === 0 ? NO_BOOKMARKS : Object.freeze(collected);
      subtreeBookmarks.set(node, frozen);
      for (let i = 0; i < frozen.length; i += 1) addAnchor(frozen[i]!);
      return;
    }
    for (let i = 0; i < node.children.length; i += 1) walk(node.children[i]!);
  };
  walk(part.root);
  partBookmarkIndexes.set(part, index);
  return index;
}
