import { ChildCounter } from '../package/child-edits.ts';
import { isContentRevisionKind, WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';
import { holdsNone, REVISION } from '../package/paragraph-content-flags.ts';
import { keepsSubtreeMemo } from '../package/subtree-memo-policy.ts';
import { REVISION_PROPERTY_CONTAINERS } from './revision-property-records.ts';
import { CELL_REVISION_NAMES } from './revision-table-plan.ts';

export const MARK_MOVE_NAMES: ReadonlySet<string> = new Set(['moveFrom', 'moveTo']);

const POTENTIAL_REVISION_LOCAL_NAMES: ReadonlySet<string> = new Set([
  ...MARK_MOVE_NAMES,
  ...CELL_REVISION_NAMES,
  ...REVISION_PROPERTY_CONTAINERS.keys(),
  'ins',
  'del',
  'numberingChange',
]);

/** The detailed classifier also checks the parent of a legacy numbering record. */
export function isNamedRevision(node: OoxmlElement, numberingParent: boolean): boolean {
  if (isContentRevisionKind(node.kind)) return true;
  const local = node.localName;
  if (!POTENTIAL_REVISION_LOCAL_NAMES.has(local)) return false;
  return numberingParent || local !== 'numberingChange';
}

/** Cheap canonical preflight for an element that may produce a review revision item. @internal */
export function isPotentialRevisionElement(node: OoxmlNode): boolean {
  if (node.kind === 'textValue') return false;
  if (node.kind === 'moveFromRangeStart' || node.kind === 'moveToRangeStart') return true;
  if (node.namespaceUri !== WML_NAMESPACE_URI) return false;
  return isContentRevisionKind(node.kind) || POTENTIAL_REVISION_LOCAL_NAMES.has(node.localName);
}

const candidates = new WeakMap<OoxmlElement, boolean>();

/** A long list near the top keeps its count, so an edit reads the children that it changed. */
const COUNTED_CHILDREN = 64;
const COUNTED_LEVELS = 8;
const candidateChildren = new ChildCounter((child) => mayHaveRevisionSite(child, COUNTED_LEVELS));

/** A neighboring edit retains the exact negative answer for each unchanged subtree. */
export function mayHaveRevisionSite(node: OoxmlNode, depth = 0): boolean {
  if (node.kind === 'textValue') return false;
  const children = node.children;
  if (children.length === 0) return isPotentialRevisionElement(node);
  if (holdsNone(node, REVISION)) return false;
  const cached = candidates.get(node);
  if (cached !== undefined) return cached;
  // Let the ordinary classifier decide deeply nested content. It owns all positive answers.
  if (depth >= 64) return true;
  const result =
    isPotentialRevisionElement(node) ||
    (depth < COUNTED_LEVELS && children.length >= COUNTED_CHILDREN
      ? candidateChildren.count(children) > 0
      : children.some((child) => mayHaveRevisionSite(child, depth + 1)));
  if (keepsSubtreeMemo(node)) candidates.set(node, result);
  return result;
}
