import { cachedUniqueNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';

/**
 * Whether a body paragraph can sit in a table cell. A w:p (CT_P, ECMA-376 Part 1
 * §17.3.1.22) is in a table only when a w:tc (CT_Tc, §17.4.65) holds it, directly or
 * through block content controls, text boxes or nested tables. The answer comes
 * from the part's existing node index, so a caret in body text does not walk every
 * page of the layout to learn that no table holds it.
 *
 * Answers true on any doubt: a paragraph of another part (a header, a footer, a
 * note), a part without a node index, an unknown node, or a demoted generic cell.
 * Then the layout lookup keeps the final word.
 */
export function paragraphMaybeInTableCell(part: OoxmlPart, paragraphId: string): boolean {
  if (!paragraphId.startsWith(`${part.name}#`)) return true;
  const known = lastAnswer.get(part.root);
  if (known?.paragraphId === paragraphId) return known.inCell;
  // Never build the index here: that is a walk over the whole part.
  if (!cachedUniqueNode(part.root, paragraphId)) return true;
  const inCell = hasCellAbove(part, paragraphId);
  lastAnswer.set(part.root, { paragraphId, inCell });
  return inCell;
}

/** Every handle and button of a table asks about the same caret after an edit. */
const lastAnswer = new WeakMap<
  OoxmlPart['root'],
  { readonly paragraphId: string; readonly inCell: boolean }
>();

function hasCellAbove(part: OoxmlPart, paragraphId: string): boolean {
  let current = parentNodeOf(part, paragraphId);
  let hops = 0;
  while (current) {
    if (current.kind === 'tableCell') return true;
    if (current.kind === 'generic' && current.localName === 'tc') return true;
    if ((hops += 1) > 64) return true;
    current = parentNodeOf(part, current.id);
  }
  return false;
}
