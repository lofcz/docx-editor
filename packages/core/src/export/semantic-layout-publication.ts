// Runtime immutability boundary for semantic records handed to exporter consumers.

import type { LineRecord, SemanticLayout } from '../layout/semantic-records.ts';
import { placedLiteral, placedLiteralPublicationTargets } from '../layout/literal-line-geometry.ts';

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

  if (Array.isArray(value)) {
    let pushed = false;
    try {
      for (let index = 0; index < value.length; index += 1) {
        const item = value[index];
        if (typeof item === 'function') {
          throw new TypeError('Semantic layout publication encountered a function value');
        }
        if (item !== null && typeof item === 'object' && !publishedImmutable.has(item)) {
          if (!pushed) {
            activePath.add(value);
            pushed = true;
          }
          freezePublishedValue(item, activePath, undefined, trustedRoots);
        }
      }
      Object.freeze(value);
      publishedImmutable.add(value);
    } finally {
      if (pushed) activePath.delete(value);
    }
    return;
  }

  // Semantic records are plain data. Fail closed if that contract evolves: silently exposing a
  // mutable Map, typed array, class, or accessor would reopen cross-exporter cache poisoning.
  if (!isPlainRecord(value)) {
    throw new TypeError('Semantic layout publication encountered a non-record value');
  }

  const keys = Reflect.ownKeys(value);
  let pushed = false;
  try {
    for (let index = 0; index < keys.length; index += 1) {
      const key = keys[index]!;
      const descriptor = Object.getOwnPropertyDescriptor(value, key);
      if (!descriptor) continue;
      if (!('value' in descriptor)) {
        if (key === 'spans' && placedLiteral(value as LineRecord)) {
          const spans = descriptor.get?.call(value);
          if (typeof spans === 'function') {
            throw new TypeError('Semantic layout publication encountered a function value');
          }
          if (spans !== null && typeof spans === 'object' && !publishedImmutable.has(spans)) {
            if (!pushed) {
              activePath.add(value);
              pushed = true;
            }
            freezePublishedValue(spans, activePath, key, trustedRoots);
          }
          continue;
        }
        throw new TypeError('Semantic layout publication encountered an accessor property');
      }
      if (OPAQUE_PUBLICATION_FIELDS.has(key)) continue;
      const child = descriptor.value;
      if (typeof child === 'function') {
        throw new TypeError('Semantic layout publication encountered a function value');
      }
      if (child !== null && typeof child === 'object' && !publishedImmutable.has(child)) {
        if (!pushed) {
          activePath.add(value);
          pushed = true;
        }
        freezePublishedValue(child, activePath, key, trustedRoots);
      }
    }
    Object.freeze(value);
    publishedImmutable.add(value);
  } finally {
    if (pushed) activePath.delete(value);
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
      freezePublishedValue(root, sharedActivePath, key);
      trustedFurnitureRoots.add(root);
    }
  }
  const freezeArrayWithSharedVisits = (
    values: readonly unknown[],
    trustedRoots?: ReadonlySet<object>
  ): void => {
    if (publishedImmutable.has(values)) return;
    for (let i = 0; i < values.length; i += 1) {
      freezePublishedValue(values[i], sharedActivePath, undefined, trustedRoots);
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
    freezePublishedValue(descriptor.value, sharedActivePath, key);
  }
  Object.freeze(layout);
  publishedImmutable.add(layout);
  return layout;
}

function freezeEngineValue(
  value: unknown,
  activePath: Set<object>,
  trustedRoots?: ReadonlySet<object>
): void {
  if (typeof value === 'function') {
    throw new TypeError('Semantic layout publication encountered a function value');
  }
  if (value === null || typeof value !== 'object') return;
  if (publishedImmutable.has(value)) return;
  if (trustedRoots?.has(value)) return;
  if (activePath.has(value)) {
    throw new TypeError('Semantic layout publication encountered a cyclic record graph');
  }

  if (Array.isArray(value)) {
    let pushed = false;
    try {
      for (let index = 0; index < value.length; index += 1) {
        const item = value[index];
        if (typeof item === 'function') {
          throw new TypeError('Semantic layout publication encountered a function value');
        }
        if (item !== null && typeof item === 'object' && !publishedImmutable.has(item)) {
          if (!pushed) {
            activePath.add(value);
            pushed = true;
          }
          freezeEngineValue(item, activePath, trustedRoots);
        }
      }
      Object.freeze(value);
      publishedImmutable.add(value);
    } finally {
      if (pushed) activePath.delete(value);
    }
    return;
  }

  let hasObjectChild = false;
  let pushed = false;
  try {
    // Fast enumeration over plain engine-produced records (no Reflect.ownKeys/descriptor
    // overhead per property). `placedLiteral` lines expose lazy `spans`: freezing the shared
    // piece metadata (`props`, `style`, `link`) and the line itself ensures `readPlacedSpans`
    // emits recursively frozen spans on demand without eagerly materializing every line.
    const literalTargets = placedLiteralPublicationTargets(value as LineRecord);
    if (literalTargets !== undefined) {
      hasObjectChild = true;
      const { piece, spans } = literalTargets;
      if (piece.props && !publishedImmutable.has(piece.props)) {
        activePath.add(value);
        pushed = true;
        freezeEngineValue(piece.props, activePath, trustedRoots);
      }
      if (piece.style && !publishedImmutable.has(piece.style)) {
        if (!pushed) {
          activePath.add(value);
          pushed = true;
        }
        freezeEngineValue(piece.style, activePath, trustedRoots);
      }
      if (piece.link && !publishedImmutable.has(piece.link)) {
        if (!pushed) {
          activePath.add(value);
          pushed = true;
        }
        freezeEngineValue(piece.link, activePath, trustedRoots);
      }
      if (spans !== undefined && !publishedImmutable.has(spans)) {
        if (!pushed) {
          activePath.add(value);
          pushed = true;
        }
        freezeEngineValue(spans, activePath, trustedRoots);
      }
    }
    for (const key in value) {
      if (key === 'part' || key === 'validatedHandle') continue;
      if (key === 'spans' && literalTargets !== undefined) continue;
      const child = (value as Record<string, unknown>)[key];
      if (typeof child === 'function') {
        throw new TypeError('Semantic layout publication encountered a function value');
      }
      if (child !== null && typeof child === 'object') {
        hasObjectChild = true;
        if (!publishedImmutable.has(child)) {
          if (!pushed) {
            activePath.add(value);
            pushed = true;
          }
          freezeEngineValue(child, activePath, trustedRoots);
        }
      }
    }
    Object.freeze(value);
    // Primitive-only leaf records (`box`, `range`, `style`) are tiny and cheap to freeze
    // without growing the ephemeron table by hundreds of thousands of entries.
    if (hasObjectChild) publishedImmutable.add(value);
  } finally {
    if (pushed) activePath.delete(value);
  }
}

/**
 * Fast-path publication for freshly built engine-owned semantic layouts inside `export-session`.
 *
 * Preserves the exact recursive immutability and opaque-field contract of
 * {@link publishImmutableSemanticLayout} while avoiding per-property descriptor allocation on
 * trusted engine-produced plain records. External callers continue to use
 * {@link publishImmutableSemanticLayout}.
 * @internal
 */
export function publishEngineSemanticLayout<T extends SemanticLayout>(layout: T): T {
  if (publishedImmutable.has(layout)) return layout;
  const trustedFurnitureRoots = new Set<object>();
  const sharedActivePath = new Set<object>([layout]);
  const pages = layout.pages;
  for (let i = 0; i < pages.length; i += 1) {
    const page = pages[i];
    if (page === null || typeof page !== 'object') continue;
    const header = page.header;
    if (header && !trustedFurnitureRoots.has(header)) {
      freezeEngineValue(header, sharedActivePath);
      trustedFurnitureRoots.add(header);
    }
    const footer = page.footer;
    if (footer && !trustedFurnitureRoots.has(footer)) {
      freezeEngineValue(footer, sharedActivePath);
      trustedFurnitureRoots.add(footer);
    }
  }
  const freezeArray = (values: readonly unknown[], trustedRoots?: ReadonlySet<object>): void => {
    if (publishedImmutable.has(values)) return;
    for (let i = 0; i < values.length; i += 1) {
      freezeEngineValue(values[i], sharedActivePath, trustedRoots);
    }
    Object.freeze(values);
    publishedImmutable.add(values);
  };
  for (const key in layout) {
    const child = (layout as Record<string, unknown>)[key];
    if (key === 'pages' && Array.isArray(child)) {
      freezeArray(child, trustedFurnitureRoots);
      continue;
    }
    if (key === 'reviewArtifacts' && Array.isArray(child)) {
      freezeArray(child);
      continue;
    }
    freezeEngineValue(child, sharedActivePath);
  }
  Object.freeze(layout);
  publishedImmutable.add(layout);
  return layout;
}
