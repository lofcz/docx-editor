import {
  parentNodeOf,
  WML_NAMESPACE_URI,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import {
  collectFlowBlocks,
  isContentControl,
  isContentControlContent,
} from '../store/package/content-control-walk.ts';
import { hiddenRetiredParagraphs } from '../store/package/retired-paragraph.ts';

/** Flatten content controls within one flow; tables and story roots remain boundaries. */
export function previousListParagraphs(
  part: OoxmlPart,
  paragraph: OoxmlElement
): readonly OoxmlElement[] {
  const previous: OoxmlElement[] = [];
  let from: OoxmlNode = paragraph;
  let parent = parentNodeOf(part, from.id);
  // The parent of a table cell or a story root is not in the flow, so the walk ends there.
  for (let depth = 0; parent && depth <= 64; depth += 1) {
    for (const block of flowBlocksBefore(parent.children, from.id))
      if (previous.unshift(block) === 2) return previous;
    const transparent =
      (parent.namespaceUri === WML_NAMESPACE_URI && parent.localName === 'customXml') ||
      isContentControl(parent) ||
      isContentControlContent(parent);
    if (!transparent) break;
    from = parent;
    parent = parentNodeOf(part, from.id);
  }
  return [];
}

/** The blocks of a flow before the child `id`, the nearest first. Reads no further than asked. */
function* flowBlocksBefore(
  children: readonly OoxmlNode[],
  id: string
): Generator<OoxmlElement, void> {
  const hidden = hiddenRetiredParagraphs(children);
  for (let at = children.findIndex((child) => child.id === id) - 1; at >= 0; at -= 1) {
    const child = children[at]!;
    if (!hidden.has(child.id)) yield* collectFlowBlocks([child]).reverse();
  }
}

/** Text projection alone cannot distinguish an empty paragraph from an image or field. */
export function isBlankListSeparator(paragraph: OoxmlElement): boolean {
  const blank = (node: OoxmlNode): boolean => {
    if (node.kind === 'textValue') return /^[ \t\u00a0]*$/.test(node.value);
    if (node.namespaceUri !== WML_NAMESPACE_URI) return false;
    if (node.localName === 'pPr')
      return !node.children.some(
        (child) => child.kind !== 'textValue' && child.localName === 'sectPr'
      );
    if (node.localName === 'rPr' || node.localName === 'tab') return true;
    if (
      ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'proofErr'].includes(
        node.localName
      )
    )
      return true;
    if (!['p', 'r', 't', 'hyperlink'].includes(node.localName)) return false;
    return node.children.every(blank);
  };
  return blank(paragraph);
}
