import { XML_NAMESPACE_URI } from './ooxml-shared.ts';
import type {
  OoxmlAttribute,
  OoxmlElement,
  OoxmlNamespaceBinding,
  OoxmlNode,
} from './ooxml-tree.ts';
import type { XmlNode } from './xml-reader.ts';

export const EMPTY_ATTRIBUTES: readonly OoxmlAttribute[] = Object.freeze([]);
export const EMPTY_NAMESPACE_BINDINGS: readonly OoxmlNamespaceBinding[] = Object.freeze([]);
export const EMPTY_NODE_CHILDREN: readonly OoxmlNode[] = Object.freeze([]);
export const EMPTY_XML_CHILDREN: readonly XmlNode[] = Object.freeze([]);

export function freezeNamespaceBindings(
  authored: readonly OoxmlNamespaceBinding[]
): readonly OoxmlNamespaceBinding[] {
  if (authored.length === 0) return EMPTY_NAMESPACE_BINDINGS;
  if (Object.isFrozen(authored)) return authored;
  for (let i = 0; i < authored.length; i += 1) Object.freeze(authored[i]!);
  return Object.freeze(authored);
}

export function freezeAttributesList(
  attributes: readonly OoxmlAttribute[]
): readonly OoxmlAttribute[] {
  if (!Object.isFrozen(attributes)) {
    for (let i = 0; i < attributes.length; i += 1) Object.freeze(attributes[i]!);
    Object.freeze(attributes);
  }
  return attributes;
}

export function freezeChildrenList(
  finalChildren: readonly OoxmlNode[],
  converted: readonly OoxmlNode[],
  deepFreeze: (node: OoxmlNode) => OoxmlNode
): readonly OoxmlNode[] {
  if (finalChildren.length === 0) return EMPTY_NODE_CHILDREN;
  if (finalChildren !== converted) {
    for (let i = 0; i < finalChildren.length; i += 1) {
      const child = finalChildren[i]!;
      if (!Object.isFrozen(child)) deepFreeze(child);
    }
  }
  return Object.isFrozen(finalChildren) ? finalChildren : Object.freeze(finalChildren);
}

export function buildFrozenElement(
  id: string,
  kind: OoxmlElement['kind'],
  namespaceUri: string,
  localName: string,
  prefix: string | undefined,
  authoredNamespaces: readonly OoxmlNamespaceBinding[],
  attributes: readonly OoxmlAttribute[],
  finalChildren: readonly OoxmlNode[],
  converted: readonly OoxmlNode[]
): OoxmlElement {
  const namespaceBindings =
    authoredNamespaces === EMPTY_NAMESPACE_BINDINGS
      ? EMPTY_NAMESPACE_BINDINGS
      : freezeNamespaceBindings(authoredNamespaces);
  const frozenAttributes =
    attributes === EMPTY_ATTRIBUTES ? EMPTY_ATTRIBUTES : freezeAttributesList(attributes);
  const children =
    finalChildren === EMPTY_NODE_CHILDREN
      ? EMPTY_NODE_CHILDREN
      : freezeChildrenList(finalChildren, converted, deepFreezeNode);
  const node =
    prefix === undefined
      ? {
          id,
          kind,
          namespaceUri,
          localName,
          namespaceBindings,
          attributes: frozenAttributes,
          children,
        }
      : {
          id,
          kind,
          namespaceUri,
          localName,
          prefix,
          namespaceBindings,
          attributes: frozenAttributes,
          children,
        };
  return Object.freeze(node) as OoxmlElement;
}

export function deepFreezeNode(node: OoxmlNode): OoxmlNode {
  if (Object.isFrozen(node)) return node;
  if (node.kind === 'textValue') return Object.freeze(node);
  if (!Object.isFrozen(node.attributes)) {
    for (const attribute of node.attributes) Object.freeze(attribute);
    Object.freeze(node.attributes);
  }
  if (!Object.isFrozen(node.namespaceBindings)) {
    for (const binding of node.namespaceBindings) Object.freeze(binding);
    Object.freeze(node.namespaceBindings);
  }
  for (const child of node.children) deepFreezeNode(child);
  Object.freeze(node.children);
  return Object.freeze(node);
}

export function resolvedXmlSpace(
  attributes: readonly OoxmlAttribute[],
  inheritedPreserve: boolean
): boolean {
  if (attributes.length === 0) return inheritedPreserve;
  for (let i = 0; i < attributes.length; i += 1) {
    const attribute = attributes[i]!;
    if (attribute.namespaceUri === XML_NAMESPACE_URI && attribute.localName === 'space') {
      return attribute.value === 'preserve'
        ? true
        : attribute.value === 'default'
          ? false
          : inheritedPreserve;
    }
  }
  return inheritedPreserve;
}

export type { OoxmlElement };

const MAX_ENTRIES = 2_048;
const MAX_KEY_BYTES = 1024 * 1024;

/**
 * One string per attribute list, length-framed so no value can forge a field boundary. It
 * covers every field and the attribute order. An absent prefix (`-`) and a present one (a
 * length, then `:`) cannot be confused.
 */
function attributesKey(attributes: readonly OoxmlAttribute[]): string {
  let key = '';
  for (const { kind, namespaceUri, prefix, localName, value } of attributes) {
    key += `${kind.length}:${kind}${namespaceUri.length}:${namespaceUri}`;
    key += prefix === undefined ? '-' : `${prefix.length}:${prefix}`;
    key += `${localName.length}:${localName}${value.length}:${value}`;
  }
  return key;
}

/** Shares immutable metadata within one part read, without retaining document nodes. */
export class OoxmlReadMetadata {
  private readonly attributes = new Map<string, readonly OoxmlAttribute[]>();
  private keyBytes = 0;
  /** Reads of a shared, frozen authored record, with the namespace scope they were read in. */
  private readonly recordReads = new WeakMap<
    object,
    { readonly bindings: ReadonlyMap<string, string>; readonly read: unknown }
  >();
  /** 1-slot scope cache: 99%+ of elements in a part share the root namespace bindings map. */
  private lastNameBindings: ReadonlyMap<string, string> | undefined;
  private lastNameMap: Map<string, unknown> | undefined;
  private lastEmptyDeclBindings: ReadonlyMap<string, string> | undefined;
  private lastEmptyDecl:
    | {
        readonly bindings: ReadonlyMap<string, string>;
        readonly authored: readonly OoxmlNamespaceBinding[];
      }
    | undefined;

  /** Reuse the `{ bindings, authored: EMPTY_NAMESPACE_BINDINGS }` wrapper for one scope. */
  emptyDeclarations(bindings: ReadonlyMap<string, string>): {
    readonly bindings: ReadonlyMap<string, string>;
    readonly authored: readonly OoxmlNamespaceBinding[];
  } {
    if (this.lastEmptyDeclBindings === bindings && this.lastEmptyDecl !== undefined) {
      return this.lastEmptyDecl;
    }
    const decl = { bindings, authored: EMPTY_NAMESPACE_BINDINGS };
    this.lastEmptyDeclBindings = bindings;
    this.lastEmptyDecl = decl;
    return decl;
  }

  /** Memoize expanded element name resolution for `(authoredName, bindings)` within one part read. */
  resolveElementName<T>(
    authoredName: string,
    bindings: ReadonlyMap<string, string>,
    resolve: (authoredName: string, bindings: ReadonlyMap<string, string>) => T
  ): T {
    let map: Map<string, unknown>;
    if (this.lastNameBindings === bindings && this.lastNameMap !== undefined) {
      map = this.lastNameMap;
    } else {
      map = new Map<string, unknown>();
      this.lastNameBindings = bindings;
      this.lastNameMap = map;
    }
    const cached = map.get(authoredName);
    if (cached !== undefined) return cached as T;
    const resolved = resolve(authoredName, bindings);
    if (map.size < MAX_ENTRIES) map.set(authoredName, resolved);
    return resolved;
  }

  /**
   * The read of the authored attribute `record` in scope `bindings`, remembered. Only a frozen
   * record is remembered: the XML reader freezes the records it shares between elements with
   * equal attribute text, and the read depends on the record and the scope alone.
   */
  recordRead<T>(record: object, bindings: ReadonlyMap<string, string>, read: () => T): T {
    if (!Object.isFrozen(record)) return read();
    const known = this.recordReads.get(record);
    if (known !== undefined && known.bindings === bindings) return known.read as T;
    const value = read();
    this.recordReads.set(record, { bindings, read: value });
    return value;
  }

  shareAttributes(attributes: readonly OoxmlAttribute[]): readonly OoxmlAttribute[] {
    if (attributes.length === 0) return EMPTY_ATTRIBUTES;
    const key = attributesKey(attributes);
    // A hit does not move the entry. Reordering on every hit cost more than the sharing saved
    // on a long part; eviction stays oldest-first.
    const cached = this.attributes.get(key);
    if (cached) return cached;
    const bytes = key.length * 2;
    if (bytes > MAX_KEY_BYTES) return attributes;
    for (const attribute of attributes) Object.freeze(attribute);
    Object.freeze(attributes);
    this.attributes.set(key, attributes);
    this.keyBytes += bytes;
    for (const [oldest] of this.attributes) {
      if (this.attributes.size <= MAX_ENTRIES && this.keyBytes <= MAX_KEY_BYTES) break;
      this.attributes.delete(oldest);
      this.keyBytes -= oldest.length * 2;
    }
    return attributes;
  }
}
