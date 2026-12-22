// The `w:sdt` an inline control insertion writes (`CT_SdtRun`, ECMA-376 Part 1 §17.5.2.31).

import { fnv1a32 } from '../package/para-id.ts';
import { runElement, textElement } from './tree-op-inline-elements.ts';
import { WML_NAMESPACE_URI, type OoxmlNode } from '../package/ooxml-tree.ts';

/** Deep copy with FRESH node ids — reusing ids would corrupt the part's node index. */
export function remintClone(node: OoxmlNode, nextId: () => string): OoxmlNode {
  if (node.kind === 'textValue') {
    return { id: nextId(), kind: 'textValue', value: node.value };
  }
  return {
    ...node,
    id: nextId(),
    children: node.children.map((child) => remintClone(child, nextId)),
  } as OoxmlNode;
}

/** Build the `w:sdt` element: typed kinds, so reads see an ordinary content control. */
export function inlineContentControlElement(
  nextId: () => string,
  op: {
    readonly tag: string;
    readonly text: string;
    readonly alias?: string;
    readonly lock?: 'sdtLocked' | 'sdtContentLocked' | 'contentLocked';
    readonly dataBinding?: {
      readonly prefixMappings: string;
      readonly xpath: string;
      readonly storeItemId: string;
    };
  },
  inheritedRunProperties: OoxmlNode | null = null
): OoxmlNode {
  const wmlAttribute = (localName: string, value: string) =>
    ({
      kind: 'genericExtension',
      namespaceUri: WML_NAMESPACE_URI,
      localName,
      prefix: 'w',
      value,
    }) as const;
  const valued = (localName: string, value: string): OoxmlNode =>
    ({
      id: nextId(),
      kind: 'generic',
      namespaceUri: WML_NAMESPACE_URI,
      localName,
      prefix: 'w',
      namespaceBindings: [],
      attributes: [
        {
          kind: 'genericExtension',
          namespaceUri: WML_NAMESPACE_URI,
          localName: 'val',
          prefix: 'w',
          value,
        },
      ],
      children: [],
    }) as unknown as OoxmlNode;
  // Property leaves stay GENERIC under a typed properties node — the same shape
  // the parser produces, so a document that round-trips through this op is
  // indistinguishable from one that was authored elsewhere.
  const propertiesId = nextId();
  // Controls in saved files carry `w:id` — and an id-less control can be DROPPED
  // on resave, which silently deleted the chip on a cloud
  // round-trip. Deterministic (FNV-1a over the minted node id + tag): same
  // session state produces the same bytes, so the save/reopen digests stay
  // stable. ST_DecimalNumber, positive, never zero. Emitted in CT_SdtPr's
  // schema sequence (alias, tag, id, lock) — the deep validator enforces it.
  const wordId = String(fnv1a32(`${propertiesId} ${op.tag}`) & 0x7fffffff || 1);
  // `w:dataBinding` sits after `w:lock` and before `w:label` in CT_SdtPr's
  // sequence (§17.5.2.6). Out of order, it makes the whole document invalid rather
  // than one ignored element, so this is load-bearing rather than tidy —
  // `CONTENT_CONTROL_PROPERTY_ORDER` spells the same sequence and
  // `insert-custom-node-payload.test.ts` asserts what this emits.
  const binding = op.dataBinding;
  const dataBinding = (): OoxmlNode =>
    ({
      id: nextId(),
      kind: 'contentControlDataBinding',
      namespaceUri: WML_NAMESPACE_URI,
      localName: 'dataBinding',
      prefix: 'w',
      namespaceBindings: [],
      attributes: [
        wmlAttribute('prefixMappings', binding!.prefixMappings),
        wmlAttribute('xpath', binding!.xpath),
        // `storeItemID`, with that capitalization: it is the attribute name in
        // the schema, and consumers match it case-sensitively.
        wmlAttribute('storeItemID', binding!.storeItemId),
      ],
      children: [],
    }) as unknown as OoxmlNode;
  const properties = {
    id: propertiesId,
    kind: 'contentControlProperties',
    namespaceUri: WML_NAMESPACE_URI,
    localName: 'sdtPr',
    prefix: 'w',
    namespaceBindings: [],
    attributes: [],
    children: [
      ...(op.alias === undefined ? [] : [valued('alias', op.alias)]),
      valued('tag', op.tag),
      valued('id', wordId),
      ...(op.lock === undefined ? [] : [valued('lock', op.lock)]),
      ...(binding ? [dataBinding()] : []),
    ],
  } as unknown as OoxmlNode;
  const content = {
    id: nextId(),
    kind: 'contentControlContent',
    namespaceUri: WML_NAMESPACE_URI,
    localName: 'sdtContent',
    prefix: 'w',
    namespaceBindings: [],
    attributes: [],
    children: [
      runElement(nextId, [
        ...(inheritedRunProperties ? [inheritedRunProperties] : []),
        textElement(nextId, op.text),
      ]),
    ],
  } as unknown as OoxmlNode;
  return {
    id: nextId(),
    kind: 'contentControl',
    namespaceUri: WML_NAMESPACE_URI,
    localName: 'sdt',
    prefix: 'w',
    namespaceBindings: [],
    attributes: [],
    children: [properties, content],
  } as unknown as OoxmlNode;
}
