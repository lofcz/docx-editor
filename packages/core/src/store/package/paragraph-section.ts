// The section of a body paragraph, from the section marks before it.
//
// A paragraph belongs to the section that the next mark closes (`w:sectPr`, ECMA-376 Part 1,
// 17.6.18), so its index is the number of marks before its block. The places of the marks follow
// the edits of each child list, and the way up from the paragraph is as long as its nesting.

import { sectionMarksBefore } from './hf-references.ts';
import { findNode, parentNodeOf } from './ooxml-edit.ts';
import type { OoxmlNode, OoxmlPart } from './ooxml-tree.ts';
import { hiddenRetiredParagraphs } from './retired-paragraph.ts';
import { blockStoryContainerChildren } from './story-blocks.ts';

/** The index of the section that holds a paragraph of the body, or null for any other id. */
export function bodyParagraphSection(part: OoxmlPart, paragraphId: string): number | null {
  const paragraph = findNode(part, paragraphId);
  if (paragraph?.kind !== 'paragraph') return null;
  const way: OoxmlNode[] = [paragraph];
  let parent = parentNodeOf(part, paragraphId);
  while (parent && parent.kind !== 'body') {
    // The paragraphs of a text box are a story of their own.
    if (parent.kind === 'paragraph') return null;
    way.push(parent);
    parent = parentNodeOf(part, parent.id);
  }
  if (!parent) return null;
  let marks = 0;
  let siblings: readonly OoxmlNode[] = parent.children;
  while (way.length > 0) {
    const node = way.pop()!;
    const place = siblings.indexOf(node);
    // Between a control and its blocks stands its content element.
    if (place < 0) continue;
    if (hiddenRetiredParagraphs(siblings).has(node.id)) return null;
    marks += sectionMarksBefore(siblings, place);
    // All cells of a table are in the section of the table.
    if (node.kind === 'table' || node.kind === 'paragraph') return marks;
    const inside = blockStoryContainerChildren(node);
    if (!inside) return null;
    siblings = inside;
  }
  return null;
}
