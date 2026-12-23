// Runtime immutability boundary for semantic records handed to exporter consumers.

import type { SemanticLayout } from '../layout/semantic-records.ts';

// Objects and arrays already validated and recursively frozen by this module can never
// become mutable, gain accessors, or form cycles later. Reusing that proof turns repeated
// style/line/page publication across incremental passes and shared records into O(1).
const publishedImmutable = new WeakSet<object>();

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
    // Fast enumeration over plain engine-produced records: no descriptor per property.
    for (const key in value) {
      if (key === 'part' || key === 'validatedHandle') continue;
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
 * Publish an exporter-facing, recursively immutable semantic record graph.
 *
 * Layout records are engine-owned immutable values once a pass settles, so sealing that graph in
 * place retains incremental side-table identities without doubling peak memory for large exports.
 * Consumers can therefore share it without one Markdown, PDF, or future exporter poisoning the
 * next. A `part` (the store tree that a header or footer came from) and a `validatedHandle` (an
 * image that its resource bundle vouches for by identity) belong to others: they keep their
 * identity and are never frozen here.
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
