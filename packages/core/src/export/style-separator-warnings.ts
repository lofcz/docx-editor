import { readOnOffChild } from '../store/package/ooxml-shared.ts';
import { WML_NAMESPACE_URI } from '../store/package/ooxml-tree.ts';
import type {
  HeadlessDocumentView,
  OoxmlElement,
  OoxmlNode,
  OoxmlPart,
} from '@docx-editor.dev/core/store';
import {
  createDocumentStyleDependencies,
  type DocumentStyleDependencies,
} from '../layout/document-style-deps.ts';
import { storyBlocks } from '../layout/story-roots.ts';
import { styleSeparatorMembersOf } from '../layout/style-separator-group.ts';
import { hiddenStyleSeparatorMark } from '../layout/style-separator-flow.ts';
import { paragraphOffsetIndex } from '../store/store/tree-op-segments.ts';
import { MAX_PART_SCAN_ELEMENTS } from '../store/package/drawing-projection.ts';
import { MAX_XML_DEPTH } from '../store/package/ooxml-drawing-rules.ts';
import type { StyleCascadeTable } from '../layout/style-cascade.ts';
const dependencies = new WeakMap<HeadlessDocumentView, DocumentStyleDependencies>();

interface HiddenMarkSubtreeEntry {
  readonly styles: StyleCascadeTable | undefined;
  readonly depth: number;
  readonly visited: number;
  readonly ids: readonly string[];
}
const NO_HIDDEN_MARK_IDS: readonly string[] = Object.freeze([]);
const hiddenMarkSubtreeCache = new WeakMap<OoxmlElement, HiddenMarkSubtreeEntry>();

function directHiddenMark(node: OoxmlNode): boolean {
  if (node.kind === 'textValue') return false;
  for (let i = 0; i < node.children.length; i += 1) {
    const child = node.children[i]!;
    if (
      child.kind !== 'textValue' &&
      child.namespaceUri === WML_NAMESPACE_URI &&
      child.localName === 'pPr'
    ) {
      for (let j = 0; j < child.children.length; j += 1) {
        const inner = child.children[j]!;
        if (
          inner.kind !== 'textValue' &&
          inner.namespaceUri === WML_NAMESPACE_URI &&
          inner.localName === 'rPr'
        ) {
          return readOnOffChild(inner, 'vanish');
        }
      }
      return false;
    }
  }
  return false;
}

/** Report preserved hidden paragraph breaks outside the supported display subset. */
export function unsupportedStyleSeparator(view: HeadlessDocumentView, part: OoxmlPart): boolean {
  let deps = dependencies.get(view);
  if (!deps) {
    deps = createDocumentStyleDependencies(view);
    dependencies.set(view, deps);
  }
  const styles = deps.styleCascade();
  // Hardly any document has a hidden mark, and the blocks of the whole story cost far more to read.
  let members: Set<string> | undefined;
  const supported = (id: string): boolean => {
    if (!members) {
      members = new Set();
      if (part === view.part())
        for (const block of storyBlocks(part, undefined, undefined, styles, deps.numberingIndex()))
          for (const member of styleSeparatorMembersOf(block)?.slice(0, -1) ?? [])
            members.add(member.paragraph.id);
    }
    return members.has(id);
  };

  let visited = 0;
  let clipped = false;
  const collectCandidateIds = (node: OoxmlNode, depth: number, out: string[]): boolean => {
    if (visited >= MAX_PART_SCAN_ELEMENTS || depth > MAX_XML_DEPTH) {
      clipped = true;
      return false;
    }
    if (node.kind === 'textValue') {
      visited += 1;
      return false;
    }
    const memoizable =
      node.kind === 'paragraph' || node.kind === 'table' || node.kind === 'tableRow';
    if (memoizable) {
      const cached = hiddenMarkSubtreeCache.get(node);
      if (
        cached &&
        cached.styles === styles &&
        cached.depth === depth &&
        visited + cached.visited <= MAX_PART_SCAN_ELEMENTS
      ) {
        visited += cached.visited;
        for (let i = 0; i < cached.ids.length; i += 1) {
          const id = cached.ids[i]!;
          if (!supported(id)) return true;
          out.push(id);
        }
        return false;
      }
    }
    const startVisited = visited;
    const startOut = out.length;
    const startClipped = clipped;
    if (++visited > MAX_PART_SCAN_ELEMENTS) {
      clipped = true;
      return false;
    }
    if (
      node.kind === 'paragraph' &&
      (hiddenStyleSeparatorMark(node, styles, false) || directHiddenMark(node)) &&
      paragraphOffsetIndex(node).length > 0
    ) {
      if (!supported(node.id)) return true;
      out.push(node.id);
    }
    for (let i = 0; i < node.children.length; i += 1) {
      if (visited >= MAX_PART_SCAN_ELEMENTS) {
        clipped = true;
        break;
      }
      if (collectCandidateIds(node.children[i]!, depth + 1, out)) return true;
    }
    if (memoizable && clipped === startClipped) {
      const ids = out.length > startOut ? Object.freeze(out.slice(startOut)) : NO_HIDDEN_MARK_IDS;
      hiddenMarkSubtreeCache.set(node, {
        styles,
        depth,
        visited: visited - startVisited,
        ids,
      });
    }
    return false;
  };
  return collectCandidateIds(part.root, 0, []);
}
