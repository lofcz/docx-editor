import { WML_NAMESPACE_URI, type OoxmlNode } from '../package/ooxml-tree.ts';
import { attributeValueOf } from './tree-op-nodes.ts';
import { build } from './tree-op-tracked-builders.ts';

/**
 * A `w:numPr` with one value written. Foreign attributes and children stay. The written value is
 * a new node, so two peers that write it at once keep both writes instead of one shared field.
 */
export function withNumberingValue(
  node: OoxmlNode,
  name: 'ilvl' | 'numId',
  value: string,
  nextId: () => string
): OoxmlNode {
  if (node.kind === 'textValue') return node;
  let found = false;
  const children = node.children.map((child) => {
    if (
      child.kind === 'textValue' ||
      child.namespaceUri !== WML_NAMESPACE_URI ||
      child.localName !== name
    )
      return child;
    found = true;
    if (attributeValueOf(child, 'val') === value) return child;
    let hasValue = false;
    const attributes = child.attributes.map((attribute) => {
      if (attribute.namespaceUri !== WML_NAMESPACE_URI || attribute.localName !== 'val')
        return attribute;
      hasValue = true;
      return { ...attribute, value };
    });
    if (!hasValue)
      attributes.push({
        kind: 'genericExtension' as const,
        namespaceUri: WML_NAMESPACE_URI,
        localName: 'val',
        prefix: 'w',
        value,
      });
    return { ...child, id: nextId(), attributes } as OoxmlNode;
  });
  if (!found) {
    const index =
      name === 'ilvl'
        ? 0
        : children.findIndex(
            (child) =>
              child.kind !== 'textValue' &&
              child.namespaceUri === WML_NAMESPACE_URI &&
              child.localName === 'ilvl'
          ) + 1;
    children.splice(
      index,
      0,
      build(
        nextId(),
        'generic',
        name,
        [
          {
            kind: 'genericExtension' as const,
            namespaceUri: WML_NAMESPACE_URI,
            localName: 'val',
            prefix: 'w',
            value,
          },
        ],
        []
      )
    );
  }
  return { ...node, children } as OoxmlNode;
}
