// Runtime immutability boundary for semantic records handed to exporter consumers.

import type { LineRecord, SemanticLayout } from '../layout/semantic-records.ts';
import { placedLiteral } from '../layout/literal-line-geometry.ts';

/**
 * Fields that deliberately retain an engine-external capability/reference.
 *
 * `part` is the canonical store tree used as provenance by header/footer records. A validated
 * image handle is identity-checked by its owning resource bundle before bytes can be minted.
 * Neither object belongs to the published semantic record graph, so publication must preserve
 * its identity and must never freeze it on a caller's behalf.
 */
const OPAQUE_PUBLICATION_FIELDS = new Set<PropertyKey>(['part', 'validatedHandle']);

// Objects and arrays already validated and recursively frozen by this module can never
// become mutable, gain accessors, or form cycles later. Reusing that proof turns repeated
// style/line/page publication across incremental passes and shared records into O(1).
const publishedImmutable = new WeakSet<object>();

function isPlainRecord(value: object): boolean {
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function freezePublishedValue(
  value: unknown,
  visited: Set<object>,
  activePath: Set<object>,
  ownerKey?: PropertyKey,
  trustedRoots?: ReadonlySet<object>
): void {
  if (ownerKey !== undefined && OPAQUE_PUBLICATION_FIELDS.has(ownerKey)) return;
  if (typeof value === 'function') {
    throw new TypeError('Semantic layout publication encountered a function value');
  }
  if (value === null || typeof value !== 'object') return;
  if (publishedImmutable.has(value)) return;
  if (trustedRoots?.has(value)) return;
  if (activePath.has(value)) {
    throw new TypeError('Semantic layout publication encountered a cyclic record graph');
  }
  if (visited.has(value)) return;
  visited.add(value);
  activePath.add(value);

  try {
    if (Array.isArray(value)) {
      for (let index = 0; index < value.length; index += 1) {
        freezePublishedValue(value[index], visited, activePath, undefined, trustedRoots);
      }
      Object.freeze(value);
      publishedImmutable.add(value);
      return;
    }

    // Semantic records are plain data. Fail closed if that contract evolves: silently exposing a
    // mutable Map, typed array, class, or accessor would reopen cross-exporter cache poisoning.
    if (!isPlainRecord(value)) {
      throw new TypeError('Semantic layout publication encountered a non-record value');
    }

    const keys = Reflect.ownKeys(value);
    for (let index = 0; index < keys.length; index += 1) {
      const key = keys[index]!;
      const descriptor = Object.getOwnPropertyDescriptor(value, key);
      if (!descriptor) continue;
      if (!('value' in descriptor)) {
        if (key === 'spans' && placedLiteral(value as LineRecord)) {
          freezePublishedValue(descriptor.get?.call(value), visited, activePath, key, trustedRoots);
          continue;
        }
        throw new TypeError('Semantic layout publication encountered an accessor property');
      }
      freezePublishedValue(descriptor.value, visited, activePath, key, trustedRoots);
    }
    Object.freeze(value);
    publishedImmutable.add(value);
  } finally {
    activePath.delete(value);
  }
}

/**
 * Publish an exporter-facing, recursively immutable semantic record graph.
 *
 * Layout records are engine-owned immutable values once a pass settles, so sealing that graph in
 * place retains incremental side-table identities without doubling peak memory for large exports.
 * Consumers can therefore share it without one Markdown, PDF, or future exporter poisoning the
 * next. Canonical parts and validated-byte capabilities remain explicitly external and retain
 * their identity without being frozen on the store or resource registry's behalf.
 * @internal
 */
export function publishImmutableSemanticLayout<T extends SemanticLayout>(layout: T): T {
  if (publishedImmutable.has(layout)) return layout;
  if (!isPlainRecord(layout)) {
    throw new TypeError('Semantic layout publication encountered a non-record value');
  }
  // Only roots are retained here, never the furniture descendants. Layout already owns the
  // roots, and this small set avoids a graph-sized ephemeron table under constrained heaps.
  const trustedFurnitureRoots = new Set<object>();
  const sharedActivePath = new Set<object>([layout]);
  for (let i = 0; i < layout.pages.length; i += 1) {
    const page = layout.pages[i];
    if (page === null || typeof page !== 'object') continue;
    for (const key of ['header', 'footer'] as const) {
      const descriptor = Object.getOwnPropertyDescriptor(page, key);
      if (!descriptor || !('value' in descriptor)) continue;
      const root = descriptor.value;
      if (root === null || typeof root !== 'object') continue;
      if (trustedFurnitureRoots.has(root)) continue;
      freezePublishedValue(root, new Set(), sharedActivePath, key);
      trustedFurnitureRoots.add(root);
    }
  }
  const freezeArrayWithSharedVisits = (
    values: readonly unknown[],
    trustedRoots?: ReadonlySet<object>
  ): void => {
    if (publishedImmutable.has(values)) return;
    // The published graph already owns every visited record, so strong membership cannot
    // extend a lifetime. ONE set across the whole array means a subtree reachable from
    // several pages (shared furniture fragments, split-table continuations) is walked once
    // per publish instead of once per page.
    const visited = new Set<object>();
    for (let i = 0; i < values.length; i += 1) {
      freezePublishedValue(values[i], visited, sharedActivePath, undefined, trustedRoots);
    }
    Object.freeze(values);
    publishedImmutable.add(values);
  };
  // Pages dominate large layouts; the furniture-only memo above additionally prevents shared
  // headers and footers from being re-walked at all.
  // Already-frozen records are still traversed: shallow freezing does not prove descendants are.
  for (const key of Reflect.ownKeys(layout)) {
    const descriptor = Object.getOwnPropertyDescriptor(layout, key);
    if (!descriptor) continue;
    if (!('value' in descriptor)) {
      throw new TypeError('Semantic layout publication encountered an accessor property');
    }
    if (key === 'pages' && Array.isArray(descriptor.value)) {
      freezeArrayWithSharedVisits(descriptor.value, trustedFurnitureRoots);
      continue;
    }
    if (key === 'reviewArtifacts' && Array.isArray(descriptor.value)) {
      freezeArrayWithSharedVisits(descriptor.value);
      continue;
    }
    freezePublishedValue(descriptor.value, new Set(), sharedActivePath, key);
  }
  Object.freeze(layout);
  publishedImmutable.add(layout);
  return layout;
}
