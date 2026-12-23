// A part that was parsed again, with the nodes of the part before it wherever a block is the same.
//
// Every edit of the store shares the nodes that it did not touch, and a layout keeps its pages by
// them. A test that writes its document anew for each edit shares nothing, so it would compare one
// full pass with another.

import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import type { PageRecord } from '../semantic-records.ts';

const contentOf = (node: OoxmlNode): string =>
  JSON.stringify(node, (key, value: unknown) => (key === 'id' ? undefined : value));

let edits = 0;

/** The same nodes under names that no node of the part before has. */
function renamed<Node extends OoxmlNode>(node: Node, edit: number): Node {
  const id = node.id.replace('#', () => `#e${edit}.`);
  return node.kind === 'textValue'
    ? { ...node, id }
    : { ...node, id, children: node.children.map((child) => renamed(child, edit)) };
}

/** `after` with the equal blocks at both ends of the body taken from `before`. */
export function sharingNodes(before: OoxmlPart, after: OoxmlPart): OoxmlPart {
  const [old, now] = [before.root.children[0], after.root.children[0]] as OoxmlElement[];
  const [left, right] = [old!.children, now!.children];
  const same = (a: OoxmlNode, b: OoxmlNode): boolean => contentOf(a) === contentOf(b);
  const shorter = Math.min(left.length, right.length);
  let start = 0;
  while (start < shorter && same(left[start]!, right[start]!)) start += 1;
  let end = 0;
  while (end < shorter - start && same(left[left.length - 1 - end]!, right[right.length - 1 - end]!))
    end += 1;
  edits += 1;
  const own = right.slice(start, right.length - end);
  const replaces = left.slice(start, left.length - end);
  const children = [
    ...left.slice(0, start),
    // A block that only changed keeps its name.
    ...own.map((node, at) =>
      own.length === replaces.length && node.id === replaces[at]!.id ? node : renamed(node, edits)
    ),
    ...left.slice(left.length - end),
  ];
  const body = { ...now!, id: old!.id, children } as OoxmlElement;
  return {
    ...after,
    root: { ...after.root, id: before.root.id, children: [body, ...after.root.children.slice(1)] },
  } as OoxmlPart;
}

/**
 * Pages as text, places to a millionth of a point: a page that moved adds the same heights in
 * another order, and the last bit of a sum depends on that.
 */
export const publishedPages = (pages: readonly PageRecord[]): string =>
  JSON.stringify(pages, (_key, value: unknown) =>
    typeof value === 'number' ? Math.round(value * 1e6) / 1e6 : value
  );
