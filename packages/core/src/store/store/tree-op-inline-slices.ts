import type { OoxmlNode, OoxmlRunNode } from '../package/ooxml-tree.ts';
import { textElement } from './tree-op-inline-elements.ts';
const XML = 'http://www.w3.org/XML/1998/namespace';
/** A native boundary space must survive when fragments are sliced or joined. */
function sliceAttributes(source: Exclude<OoxmlNode, { kind: 'textValue' }>, value: string) {
  return /^\s|\s$/.test(value)
    ? source.attributes.filter(
        (attr) =>
          !(attr.namespaceUri === XML && attr.localName === 'space' && attr.value === 'default')
      )
    : source.attributes;
}
/** Keep source element metadata on native range slices; mint only their structural identities. */
export function inlineTextSlice(mint: () => string, value: string, source: OoxmlNode): OoxmlNode {
  if (source.kind !== 'text' && source.kind !== 'deletedText') return textElement(mint, value);
  const created = textElement(mint, value, source.kind);
  return {
    ...source,
    id: created.id,
    attributes: sliceAttributes(source, value),
    children: created.kind === 'textValue' ? [] : created.children,
  } as OoxmlNode;
}
/** Join two adjacent text elements under the first one's metadata. */
export function inlineTextMerged(mint: () => string, left: OoxmlNode, right: OoxmlNode): OoxmlNode {
  if (left.kind === 'textValue' || right.kind === 'textValue')
    throw new Error('Expected text elements.');
  const a = left.children[0] ?? { id: left.id, kind: 'textValue', value: '' };
  const b = right.children[0] ?? { id: right.id, kind: 'textValue', value: '' };
  if (a?.kind !== 'textValue' || b?.kind !== 'textValue') throw new Error('Expected text leaves.');
  const created = textElement(
    mint,
    a.value + b.value,
    left.kind === 'deletedText' ? 'deletedText' : 'text'
  );
  if (created.kind === 'textValue') throw new Error('Expected text element.');
  return {
    ...left,
    id: created.id,
    attributes: sliceAttributes(left, a.value + b.value),
    children: created.children,
  } as OoxmlNode;
}

export function inlineRunSlice(
  mint: () => string,
  source: OoxmlRunNode,
  children: readonly OoxmlNode[]
): OoxmlNode {
  return { ...source, id: mint(), children } as OoxmlNode;
}

/** Source text metadata, including local QName bindings, must agree before text coalesces. */
export function sameInlineTextMetadata(
  left: OoxmlNode,
  right: OoxmlNode,
  normalizeSpace = false
): boolean {
  if (left.kind === 'textValue' || right.kind === 'textValue') return false;
  if (
    !left.attributes.length &&
    !right.attributes.length &&
    !left.namespaceBindings.length &&
    !right.namespaceBindings.length
  )
    return true;
  const attributes = (node: typeof left) =>
    JSON.stringify(
      node.attributes
        // The reader already applies xml:space. A joined leaf writes its actual boundary spaces.
        // Keep origin matching strict; only text coalescing can normalize this attribute.
        .filter(
          (attr) =>
            !(
              normalizeSpace &&
              attr.namespaceUri === XML &&
              attr.localName === 'space' &&
              (attr.value === 'preserve' || attr.value === 'default')
            )
        )
        .map((attr) => [attr.namespaceUri, attr.localName, attr.value])
        .sort()
    );
  const bindings = (node: typeof left) =>
    JSON.stringify(
      node.namespaceBindings.map((binding) => [binding.prefix, binding.namespaceUri]).sort()
    );
  return attributes(left) === attributes(right) && bindings(left) === bindings(right);
}
