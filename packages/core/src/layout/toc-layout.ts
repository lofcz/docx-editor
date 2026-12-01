// Layout-only helpers for cross-paragraph TOC complex fields.

import { fldCharType, isInstrTextNode } from '../store/package/field-nodes.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import { detectBodyTocs, type DetectedToc } from '../store/package/toc-detect.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import {
  MAX_INLINE_CONTAINER_DEPTH,
  nextInlineContainerDepth,
} from '../store/package/ooxml-shared.ts';

const visibleTextByParagraph = new WeakMap<OoxmlElement, boolean>();

/** True when a paragraph carries visible `w:t` text outside field chrome. */
function paragraphHasVisibleText(paragraph: OoxmlElement): boolean {
  const cached = visibleTextByParagraph.get(paragraph);
  if (cached !== undefined) return cached;
  const result = computeParagraphHasVisibleText(paragraph);
  visibleTextByParagraph.set(paragraph, result);
  return result;
}

function computeParagraphHasVisibleText(paragraph: OoxmlElement): boolean {
  const walk = (node: OoxmlNode, depth: number): boolean => {
    if (node.kind === 'textValue') return false;
    if (depth >= MAX_INLINE_CONTAINER_DEPTH) return false;
    if (isInstrTextNode(node) || fldCharType(node) !== null) return false;
    if (node.kind === 'text' || node.localName === 't') {
      for (const child of node.children) {
        if (child.kind === 'textValue' && child.value.trim().length > 0) return true;
      }
      return false;
    }
    const nextDepth = nextInlineContainerDepth(node, depth);
    for (const child of node.children) {
      if (child.kind !== 'textValue' && walk(child, nextDepth)) return true;
    }
    return false;
  };
  for (const child of paragraph.children) {
    if (child.kind !== 'textValue' && walk(child, 0)) return true;
  }
  return false;
}

// Parts are immutable (edits publish a new part object), so each of these id sets is a pure
// function of the part reference. Memoized by part AND carried over by `detectBodyTocs(part)`
// when the TOC boundary/result nodes keep their identities, so typing outside a TOC returns
// the exact same Set identities in O(1) without walking `findNode`.
const EMPTY_IDS: ReadonlySet<string> = new Set();
interface CarriedTocLayoutSets {
  readonly chrome: ReadonlySet<string>;
  readonly placeholder: ReadonlySet<string>;
  readonly suppressed: ReadonlySet<string>;
  readonly watched: readonly {
    readonly id: string;
    readonly node: OoxmlNode | null;
    readonly bodyIndex: number;
  }[];
}
const carriedByPart = new WeakMap<OoxmlPart, CarriedTocLayoutSets>();
const carriedByTocs = new WeakMap<readonly DetectedToc[], CarriedTocLayoutSets>();

function bodyChildrenOf(part: OoxmlPart): readonly OoxmlNode[] | null {
  if (part.root.kind === 'body') return part.root.children;
  for (const child of part.root.children) {
    if (child.kind === 'body') return child.children;
  }
  return null;
}

function bodyParagraphLookup(bodyChildren: readonly OoxmlNode[] | null): {
  readonly byId: ReadonlyMap<string, OoxmlNode>;
  readonly bodyIndexById: ReadonlyMap<string, number>;
} {
  const byId = new Map<string, OoxmlNode>();
  const bodyIndexById = new Map<string, number>();
  if (bodyChildren === null) return { byId, bodyIndexById };
  const visitSdt = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue' || depth > 8) return;
    if (node.kind === 'paragraph') {
      byId.set(node.id, node);
      return;
    }
    if (node.kind === 'contentControl' || node.kind === 'contentControlContent') {
      for (let i = 0; i < node.children.length; i += 1) {
        visitSdt(node.children[i]!, depth + 1);
      }
    }
  };
  for (let i = 0; i < bodyChildren.length; i += 1) {
    const child = bodyChildren[i]!;
    if (child.kind === 'paragraph') {
      byId.set(child.id, child);
      bodyIndexById.set(child.id, i);
    } else if (child.kind === 'contentControl') {
      visitSdt(child, 0);
    }
  }
  return { byId, bodyIndexById };
}

function tocLayoutSets(part: OoxmlPart): CarriedTocLayoutSets {
  const cached = carriedByPart.get(part);
  if (cached) return cached;
  const tocs = detectBodyTocs(part);
  if (tocs.length === 0) {
    const empty: CarriedTocLayoutSets = {
      chrome: EMPTY_IDS,
      placeholder: EMPTY_IDS,
      suppressed: EMPTY_IDS,
      watched: [],
    };
    carriedByPart.set(part, empty);
    return empty;
  }
  const bodyChildren = bodyChildrenOf(part);
  const carried = carriedByTocs.get(tocs);
  if (carried) {
    let unchanged = true;
    for (let i = 0; i < carried.watched.length; i += 1) {
      const entry = carried.watched[i]!;
      const current =
        entry.bodyIndex >= 0 && bodyChildren !== null
          ? (bodyChildren[entry.bodyIndex] ?? null)
          : findNode(part, entry.id);
      if (current !== entry.node) {
        unchanged = false;
        break;
      }
    }
    if (unchanged) {
      carriedByPart.set(part, carried);
      return carried;
    }
  }
  const { byId: bodyById, bodyIndexById } = bodyParagraphLookup(bodyChildren);
  const watched: {
    readonly id: string;
    readonly node: OoxmlNode | null;
    readonly bodyIndex: number;
  }[] = [];
  const watchedIds = new Set<string>();
  const resolveWatched = (paragraphId: string): OoxmlNode | null => {
    const bodyIndex = bodyIndexById.get(paragraphId) ?? -1;
    const node =
      bodyIndex >= 0 && bodyChildren !== null
        ? (bodyChildren[bodyIndex] ?? null)
        : (bodyById.get(paragraphId) ?? findNode(part, paragraphId));
    if (!watchedIds.has(paragraphId)) {
      watchedIds.add(paragraphId);
      watched.push({ id: paragraphId, node, bodyIndex });
    }
    return node;
  };

  const chrome = new Set<string>();
  const placeholder = new Set<string>();
  const suppressed = new Set<string>();
  for (const toc of tocs) {
    const begin = resolveWatched(toc.beginParagraphId);
    const beginCarriesResult =
      begin !== null &&
      begin.kind !== 'textValue' &&
      begin.kind === 'paragraph' &&
      paragraphHasVisibleText(begin);
    if (!beginCarriesResult) chrome.add(toc.beginParagraphId);

    let hasVisibleResult = false;
    for (let i = 0; i < toc.resultParagraphIds.length; i += 1) {
      const node = resolveWatched(toc.resultParagraphIds[i]!);
      if (
        node &&
        node.kind !== 'textValue' &&
        node.kind === 'paragraph' &&
        paragraphHasVisibleText(node)
      ) {
        hasVisibleResult = true;
        break;
      }
    }
    if (toc.beginParagraphId === toc.endParagraphId || !hasVisibleResult) {
      chrome.add(toc.endParagraphId);
    }
    if (!hasVisibleResult) {
      placeholder.add(toc.beginParagraphId);
      for (const paragraphId of toc.resultParagraphIds) suppressed.add(paragraphId);
    }
  }
  const sets: CarriedTocLayoutSets = {
    chrome: chrome.size === 0 ? EMPTY_IDS : chrome,
    placeholder: placeholder.size === 0 ? EMPTY_IDS : placeholder,
    suppressed: suppressed.size === 0 ? EMPTY_IDS : suppressed,
    watched,
  };
  carriedByTocs.set(tocs, sets);
  carriedByPart.set(part, sets);
  return sets;
}

/** TOC boundary paragraphs whose empty instruction/chrome lines are suppressed. */
export function tocFieldChromeParagraphIds(part: OoxmlPart): ReadonlySet<string> {
  return tocLayoutSets(part).chrome;
}

/**
 * Begin-paragraph ids of TOCs that have no visible cached result rows.
 *
 * Layout keeps a single caret-height line on these ids so paint can host an identifiable
 * empty-TOC furniture placeholder; ordinary field chrome on the same ids stays suppressed.
 */
export function emptyTocPlaceholderParagraphIds(part: OoxmlPart): ReadonlySet<string> {
  return tocLayoutSets(part).placeholder;
}

/**
 * Empty result-paragraph ids inside an empty TOC.
 *
 * Suppressed like field chrome so blank cached rows do not stack under the empty placeholder.
 */
export function emptyTocSuppressedResultParagraphIds(part: OoxmlPart): ReadonlySet<string> {
  return tocLayoutSets(part).suppressed;
}
