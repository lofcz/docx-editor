// What decides a part's controlled prefixes: the namespaces and authored aliases of its elements
// and attributes, and the namespaces that need a non-empty prefix because an attribute or a
// QName-valued attribute names them.
//
// One walk reads all of it before the part serializes. Each paragraph and table row answers from
// a memo, and blocks with the same answer share one object, so a save after an edit walks what
// the edit rebuilt and looks once at each other block.

import { materializeTrackedSourceBindings } from './tracked-source-bindings.ts';
import {
  MC_NAMESPACE_URI,
  MC_QNAME_LIST_ATTRIBUTES,
  XML_NAMESPACE_URI,
  XMLNS_NAMESPACE_URI,
  XSI_NAMESPACE_URI,
  resolvedPrefixNamespaceSet,
  resolvedQNameToken,
} from './ooxml-shared.ts';
import {
  isMemoizedBlock,
  memoizedPrefixNeeds,
  type BlockPrefixNeeds,
} from './ooxml-serialize-cache.ts';
import type { OoxmlAttribute, OoxmlElement, OoxmlNode } from './ooxml-tree.ts';

/** What the prefixes of a part follow from. */
export interface PrefixNeeds {
  readonly namespaceUris: Set<string>;
  readonly aliasUris: Map<string, Set<string>>;
  /** Namespaces that must have a non-empty controlled prefix (attributes, MC and XSI names). */
  readonly nonEmptyUris: Set<string>;
}

type Bindings = ReadonlyMap<string, string>;

const RESERVED_BINDINGS: Bindings = new Map([
  ['xml', XML_NAMESPACE_URI],
  ['xmlns', XMLNS_NAMESPACE_URI],
]);

const noNeeds = (): PrefixNeeds => ({
  namespaceUris: new Set(),
  aliasUris: new Map(),
  nonEmptyUris: new Set(),
});

/** Read a part from its root, yielding after each paragraph and table row. */
export function* collectPrefixNeeds(root: OoxmlElement): Generator<void, PrefixNeeds> {
  const needs = noNeeds();
  const added = new Set<BlockPrefixNeeds>();
  yield* collectOutside(root, RESERVED_BINDINGS, needs, added);
  return needs;
}

function* collectOutside(
  node: OoxmlNode,
  inherited: Bindings,
  needs: PrefixNeeds,
  added: Set<BlockPrefixNeeds>
): Generator<void, void> {
  if (node.kind === 'textValue') return;
  if (isMemoizedBlock(node)) {
    const own = memoizedPrefixNeeds(node, inherited, () => needsOfBlock(node, inherited));
    if (!added.has(own)) {
      added.add(own);
      for (const uri of own.namespaceUris) needs.namespaceUris.add(uri);
      for (const [prefix, uri] of own.aliases) addAlias(needs.aliasUris, prefix, uri);
      for (const uri of own.nonEmptyUris) needs.nonEmptyUris.add(uri);
    }
    yield;
    return;
  }
  const bindings = collectOwn(node, inherited, needs);
  for (const child of node.children) yield* collectOutside(child, bindings, needs, added);
}

function needsOfBlock(block: OoxmlNode, inherited: Bindings): BlockPrefixNeeds {
  const needs = noNeeds();
  collectInside(block, inherited, needs);
  return {
    namespaceUris: [...needs.namespaceUris],
    aliases: [...needs.aliasUris].flatMap(([prefix, uris]) =>
      [...uris].map((uri) => [prefix, uri] as const)
    ),
    nonEmptyUris: [...needs.nonEmptyUris],
  };
}

function collectInside(node: OoxmlNode, inherited: Bindings, needs: PrefixNeeds): void {
  if (node.kind === 'paragraph') node = materializeTrackedSourceBindings(node);
  if (node.kind === 'textValue') return;
  const bindings = collectOwn(node, inherited, needs);
  for (const child of node.children) collectInside(child, bindings, needs);
}

function addAlias(aliasUris: Map<string, Set<string>>, prefix: string, namespaceUri: string): void {
  const uris = aliasUris.get(prefix) ?? new Set<string>();
  uris.add(namespaceUri);
  aliasUris.set(prefix, uris);
}

/** What one element says without its children. Returns the bindings its children see. */
function collectOwn(node: OoxmlElement, inherited: Bindings, needs: PrefixNeeds): Bindings {
  // Copy-on-write: most nodes declare no namespaces, and copying the inherited map per node
  // dominated the cost of this whole-tree walk on long documents.
  let bindings = inherited;
  if (node.namespaceBindings.length > 0) {
    const own = new Map(inherited);
    for (const binding of node.namespaceBindings) {
      own.set(binding.prefix, binding.namespaceUri);
      if (binding.namespaceUri !== '') needs.namespaceUris.add(binding.namespaceUri);
      addAlias(needs.aliasUris, binding.prefix, binding.namespaceUri);
    }
    bindings = own;
  }
  if (node.namespaceUri !== '') needs.namespaceUris.add(node.namespaceUri);
  for (const attribute of node.attributes) {
    if (attribute.namespaceUri !== '') {
      needs.namespaceUris.add(attribute.namespaceUri);
      needs.nonEmptyUris.add(attribute.namespaceUri);
    }
    if (typeof attribute.value !== 'string') continue;
    try {
      if (isMcPrefixListAttribute(attribute, node)) {
        for (const namespaceUri of resolvedPrefixNamespaceSet(attribute.value, bindings))
          needs.nonEmptyUris.add(namespaceUri);
      } else if (isQNameValuedAttribute(attribute)) {
        for (const token of attribute.value.trim().split(/\s+/).filter(Boolean)) {
          const [namespaceUri] = resolvedQNameToken(token, bindings);
          if (namespaceUri !== '') needs.nonEmptyUris.add(namespaceUri);
        }
      }
    } catch {
      // Undeclared / invalid tokens fail closed later during validate/serialize.
    }
  }
  return bindings;
}

export function isMcPrefixListAttribute(attribute: OoxmlAttribute, owner: OoxmlElement): boolean {
  return (
    (attribute.namespaceUri === MC_NAMESPACE_URI &&
      (attribute.localName === 'Ignorable' || attribute.localName === 'MustUnderstand')) ||
    (owner.namespaceUri === MC_NAMESPACE_URI &&
      owner.localName === 'Choice' &&
      attribute.namespaceUri === '' &&
      attribute.localName === 'Requires')
  );
}

export function isQNameValuedAttribute(attribute: OoxmlAttribute): boolean {
  return (
    (attribute.namespaceUri === MC_NAMESPACE_URI &&
      MC_QNAME_LIST_ATTRIBUTES.has(attribute.localName)) ||
    (attribute.namespaceUri === XSI_NAMESPACE_URI && attribute.localName === 'type')
  );
}
