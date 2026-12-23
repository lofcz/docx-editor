// Where a caret types, for answers that typing there does not change.
//
// A lock, a table of contents, a form field and a control are asked at the caret on every key.
// In a paragraph of plain runs none of them depends on where in the text the caret stands.

import { findNode } from '../store/package/ooxml-edit.ts';
import type { OoxmlParagraphNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { SemanticSelection } from '../layout/semantic-interaction.ts';

const RUN_CONTENT: ReadonlySet<string> = new Set(['rPr', 't', 'tab', 'br', 'cr']);

/** Whether a paragraph holds runs of text and nothing that has a place of its own in them. */
function holdsPlainRuns(paragraph: OoxmlParagraphNode): boolean {
  for (const child of paragraph.children) {
    if (child.kind === 'textValue') return false;
    if (child.localName === 'pPr') continue;
    if (child.localName !== 'r') return false;
    for (const inner of child.children)
      if (inner.kind === 'textValue' || !RUN_CONTENT.has(inner.localName)) return false;
  }
  return true;
}

/** The paragraph of a caret in plain runs; null for a range and for every other paragraph. */
export function typingPlace(
  part: OoxmlPart | null,
  { anchor, head }: SemanticSelection
): string | null {
  if (!part || anchor.paragraphId !== head.paragraphId || anchor.offset !== head.offset) return null;
  const paragraph = findNode(part, head.paragraphId);
  return paragraph?.kind === 'paragraph' && holdsPlainRuns(paragraph) ? head.paragraphId : null;
}
