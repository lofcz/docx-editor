// Move one element to any parent that can hold it, with the namespaces it depends on.

import { contentControlLevelOf } from './content-control-nodes.ts';
import {
  findNode,
  moveNodeTo,
  namespaceScopeAt,
  parentNodeOf,
  replaceNode,
  type EditOptions,
  type OoxmlEditResult,
} from './ooxml-edit.ts';
import {
  WML_NAMESPACE_URI,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from './ooxml-tree.ts';

/**
 * Move one existing element without replacing its descendants or their identities.
 * `destinationIndex` addresses the destination's children after removing the source.
 * Namespace declarations inherited from the old parent remain meaningful at the new parent.
 */
export function moveNode(
  part: OoxmlPart,
  nodeId: string,
  destinationParentId: string,
  destinationIndex: number,
  options?: EditOptions
): OoxmlEditResult {
  const node = findNode(part, nodeId),
    source = parentNodeOf(part, nodeId),
    destination = findNode(part, destinationParentId);
  const refuse = (): OoxmlEditResult => ({
    ok: false,
    issues: [{ code: 'known-node-invariant', path: nodeId, nodeId }],
  });
  if (
    !node ||
    node.kind === 'textValue' ||
    !source ||
    !destination ||
    destination.kind === 'textValue'
  )
    return refuse();
  const levelOf = (element: OoxmlNode): string | null => {
    if (element.kind === 'paragraph' || element.kind === 'table') return 'block';
    if (element.kind === 'tableRow') return 'row';
    if (element.kind === 'tableCell') return 'cell';
    if (element.kind === 'run' || element.kind === 'hyperlink') return 'inline';
    if (element.kind === 'contentControl') {
      const level = contentControlLevelOf(element);
      return level === 'empty' ? null : level;
    }
    return null;
  };
  let targetLevel: string | null = null;
  for (
    let parent: OoxmlElement | null = destination;
    parent;
    parent = parentNodeOf(part, parent.id)
  ) {
    if (parent.kind === 'paragraph' || parent.kind === 'hyperlink') {
      targetLevel = 'inline';
      break;
    }
    if (parent.kind === 'run') {
      targetLevel = 'run';
      break;
    }
    if (parent.kind === 'table') {
      targetLevel = 'row';
      break;
    }
    if (parent.kind === 'tableRow') {
      targetLevel = 'cell';
      break;
    }
    if (
      parent.kind === 'tableCell' ||
      (parent.namespaceUri === WML_NAMESPACE_URI &&
        ['body', 'hdr', 'ftr', 'txbxContent', 'footnote', 'endnote', 'comment'].includes(
          parent.localName
        ))
    ) {
      targetLevel = 'block';
      break;
    }
    if (parent.kind === 'contentControl') {
      targetLevel = levelOf(parent);
      if (targetLevel !== null) break;
    }
  }
  const nodeLevel = levelOf(node);
  if (nodeLevel !== null && targetLevel !== null && nodeLevel !== targetLevel) return refuse();
  for (let parent: OoxmlNode | null = destination; parent; parent = parentNodeOf(part, parent.id))
    if (parent.id === nodeId) return refuse();
  const length = destination.children.length - (source.id === destination.id ? 1 : 0);
  if (!Number.isSafeInteger(destinationIndex) || destinationIndex < 0 || destinationIndex > length)
    return refuse();
  if (
    source.id === destination.id &&
    source.children.findIndex((child) => child.id === nodeId) === destinationIndex
  )
    return { ok: true, part };

  const inherited = namespaceScopeAt(part, source),
    targetScope = namespaceScopeAt(part, destination),
    own = new Set(node.namespaceBindings.map((binding) => binding.prefix));
  // Preserve bindings used only inside opaque QName-valued attributes too. Looking only at
  // element and attribute names cannot detect mc:Ignorable, XPath, or extension values.
  const bindings = [...inherited]
    .filter(
      ([prefix, uri]) => prefix !== 'xml' && !own.has(prefix) && targetScope.get(prefix) !== uri
    )
    .map(([prefix, namespaceUri]) => ({ prefix, namespaceUri }));
  let current = part;
  if (bindings.length) {
    const bound = replaceNode(
      part,
      nodeId,
      { ...node, namespaceBindings: [...node.namespaceBindings, ...bindings] } as OoxmlElement,
      { ...options, deferValidation: true }
    );
    if (!bound.ok) return bound;
    current = bound.part;
  }
  return moveNodeTo(current, nodeId, destinationParentId, destinationIndex, options);
}
