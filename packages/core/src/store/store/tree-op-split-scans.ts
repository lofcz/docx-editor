import { carryNoteReferencesAcrossTextEdit } from '../package/note-references.ts';
import {
  cachedUniqueNode,
  replaceChildren,
  spliceChildren,
  type EditOptions,
  type OoxmlEditResult,
} from '../package/ooxml-edit.ts';
import type {
  OoxmlElement,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlPart,
} from '../package/ooxml-tree.ts';
import { carryTocsAcrossBodyEdit } from '../package/toc-detect.ts';
import { carryFieldDepthsAfterParagraphEdit } from './cross-paragraph-field.ts';

/**
 * Replace one w:p (CT_P, ECMA-376 Part 1 §17.3.1.22) with two.
 * The other paragraphs keep their ancestry and order.
 */
export function replaceSplitParagraph(
  part: OoxmlPart,
  parent: OoxmlElement,
  original: OoxmlParagraphNode,
  head: OoxmlNode,
  tail: OoxmlNode,
  options?: EditOptions
): OoxmlEditResult {
  const siblings: readonly OoxmlNode[] = parent.children;
  const index =
    cachedUniqueNode(part.root, original.id) === original ? siblings.indexOf(original) : -1;
  if (index < 0) {
    const children = parent.children.flatMap((child) =>
      child.id === original.id ? [head, tail] : [child]
    );
    return replaceChildren(part, parent.id, children, options);
  }
  const place = { from: index, to: index + 1 };
  const result = spliceChildren(part, parent.id, place, [head, tail], options);
  if (result.ok && head.kind === 'paragraph' && tail.kind === 'paragraph')
    carryParagraphScans(part, result.part, parent, [original], [head, tail]);
  return result;
}

/**
 * Hand the answers of whole-part scans to a part where `added` paragraphs took the place of
 * `removed` ones among the children of `parent`. Each scan checks its own dependencies against
 * the actual paragraphs.
 */
export function carryParagraphScans(
  before: OoxmlPart,
  after: OoxmlPart,
  parent: OoxmlElement,
  removed: readonly OoxmlParagraphNode[],
  added: readonly OoxmlParagraphNode[]
): void {
  if (parent.kind === 'body') {
    const body = cachedUniqueNode(after.root, parent.id);
    if (body?.kind === 'body') carryTocsAcrossBodyEdit(parent, body, [...removed, ...added]);
  }
  carryFieldDepthsAfterParagraphEdit(before, removed, after, added);
  carryNoteReferencesAcrossTextEdit(before, removed, after, added);
}
