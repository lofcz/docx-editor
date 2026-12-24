// One tree for a side part that several documents hold with the same text.
//
// Documents made from one template carry the same styles, numbering and settings. Reading them
// again for each document costs as much as its first pages, and everything derived from a styles
// tree (`w:styles`, CT_Styles, ECMA-376 Part 1 §17.7.4.18) is then derived again, too. A part tree
// is immutable, and its node ids come from its name and the positions in it, so the same name,
// content type and text always give the same tree: a second document can hold the first one's.
//
// Only for parts without text of the document. The table holds the trees weakly: a tree lives as
// long as a document that holds it, and a new text under the same name takes the place.

import type { OoxmlPart, OoxmlPartMetadata, OoxmlReadResult } from './ooxml-tree.ts';
import type { XmlLimits } from './xml-reader.ts';

const SHARED_PARTS: ReadonlySet<string> = new Set([
  '/word/styles.xml',
  '/word/numbering.xml',
  '/word/settings.xml',
  '/word/theme/theme1.xml',
]);

/**
 * `WeakRef` is ES2021 and the workspace tsconfigs pin `lib` at ES2020, so the global is declared
 * here as far as it is used.
 */
interface PartWeakRef {
  deref(): OoxmlPart | undefined;
}
declare const WeakRef: (new (target: OoxmlPart) => PartWeakRef) | undefined;

interface KnownRead {
  readonly xml: string;
  readonly limits: string;
}

const lastRead = new Map<string, PartWeakRef>();
// The text lives with its tree, so the table keeps neither.
const readFrom = new WeakMap<OoxmlPart, KnownRead>();

const limitsKey = (limits: XmlLimits | undefined): string =>
  `${limits?.maxBytes ?? ''}|${limits?.maxElements ?? ''}`;

/** The tree that a living document read from this very text under the same limits, or null. */
export function sharedPart(
  xml: string,
  metadata: OoxmlPartMetadata,
  limits?: XmlLimits
): OoxmlPart | null {
  const part = lastRead.get(metadata.name)?.deref();
  const known = part && readFrom.get(part);
  return known &&
    known.xml === xml &&
    part.contentType === metadata.contentType &&
    known.limits === limitsKey(limits)
    ? part
    : null;
}

/** Offer a part that was just read to the documents opened after this one. */
export function sharePart(xml: string, read: OoxmlReadResult, limits?: XmlLimits): void {
  if (!read.ok || !SHARED_PARTS.has(read.part.name) || typeof WeakRef === 'undefined') return;
  readFrom.set(read.part, { xml, limits: limitsKey(limits) });
  lastRead.set(read.part.name, new WeakRef(read.part));
}
