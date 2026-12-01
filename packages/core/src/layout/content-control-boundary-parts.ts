// Which parts a boundary pass collects controls from, and their merged index.
//
// A control lives in the part that DECLARES it, and a header is a different part from the
// body. The pass used to derive boundaries from the body part alone, so a control in a header
// was never collected: it had no geometry, and its outline could neither draw nor hit-test.
//
// Extracted from `content-control-boundary-layout.ts` to keep it under the line cap. Pure
// functions over parts and layouts, with no page geometry.

import type { OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import type {
  ContentControlBoundaryRecord,
  ContentControlGeometryFragment,
  PageRecord,
  SemanticLayout,
} from './semantic-records.ts';
import { sameModelRange } from './content-control-model-range.ts';
import {
  collectedControlIndexOf,
  sameRefs,
  type CollectedControl,
  type CollectedControlIndex,
} from './content-control-boundary-layout.ts';

/**
 * The body's part, then each distinct HEADER and FOOTER part the layout draws.
 *
 * A control lives in the part that declares it, and a header is a different part from the
 * body. Deriving boundaries from the body alone meant a control in a header was never
 * collected — so it had no geometry, and its outline could neither draw nor hit-test.
 *
 * Deduplicated by part IDENTITY, because one header part is shared across every page it
 * appears on and across sections that inherit it.
 *
 * Not the note parts. A note's fragments hang off the page's note areas rather than off a page
 * story, so this pass has no origin to place their controls with. Collecting them would publish
 * boundaries the painter and the hit test cannot use.
 *
 * The table lane draws that line in two places, on purpose. `semantic-cell-selection.ts` covers
 * notes as well, because a cell selection is resolved by id and its geometry is shifted per
 * story. The HOVER walks — `semantic-table-interaction.ts` and `table-interaction-targets.ts` —
 * stop at header and footer, matching this pass. A table in a footnote is editable through the
 * editor commands and offers no row or column handles.
 */
export function boundaryParts(layout: SemanticLayout, part: OoxmlPart): readonly OoxmlPart[] {
  const parts: OoxmlPart[] = [part];
  const seen = new Set<OoxmlPart>([part]);
  const pages = layout.pages;
  for (let i = 0; i < pages.length; i += 1) {
    const page = pages[i]!;
    const headerPart = page.header?.part;
    if (headerPart && !seen.has(headerPart)) {
      seen.add(headerPart);
      parts.push(headerPart);
    }
    const footerPart = page.footer?.part;
    if (footerPart && !seen.has(footerPart)) {
      seen.add(footerPart);
      parts.push(footerPart);
    }
  }
  return parts;
}

/**
 * The collected controls of every story part, as one index.
 *
 * Each part's own index is memoized on the part, so this is a concat and two set unions —
 * the walks themselves are not repeated.
 */
const mergedControlIndexes = new WeakMap<
  OoxmlPart,
  { readonly parts: readonly OoxmlPart[]; readonly index: CollectedControlIndex }
>();

/**
 * The retained previous merge, guarded by the per-part INDEX identities. A keystroke mints a
 * new body part, so the part-keyed memo above misses by design — but the body's own index
 * comes back by identity when its controls are unchanged, and an identical index tuple
 * proves the merge cannot differ. Keyed weakly on the body's index, so a closed document's
 * merge dies with its index instead of staying pinned in a module slot.
 */
const mergedIndexByBodyIndex = new WeakMap<
  CollectedControlIndex,
  {
    readonly indexes: readonly CollectedControlIndex[];
    readonly index: CollectedControlIndex;
  }
>();

export function collectedControlIndexOverParts(parts: readonly OoxmlPart[]): CollectedControlIndex {
  if (parts.length === 1) return collectedControlIndexOf(parts[0]!);
  // Memoized on the BODY part, guarded by the exact part list. Each part's own index is
  // already memoized, but the merge was not, and one layout pass makes several passes over it.
  // Part objects are immutable, so identity is the whole comparison.
  const cached = mergedControlIndexes.get(parts[0]!);
  if (cached && sameRefs(cached.parts, parts)) return cached.index;

  const indexes = parts.map((storyPart) => collectedControlIndexOf(storyPart));
  const slot = mergedIndexByBodyIndex.get(indexes[0]!);
  if (slot && sameRefs(slot.indexes, indexes)) {
    mergedControlIndexes.set(parts[0]!, { parts, index: slot.index });
    return slot.index;
  }

  const controls: CollectedControl[] = [];
  const neededBlockIds = new Set<string>();
  const neededParagraphIds = new Set<string>();
  for (const index of indexes) {
    // A LOOP, not a spread: the control count comes from a file, and spreading an unbounded
    // array into `push` throws `RangeError` once it is large enough.
    for (const control of index.controls) controls.push(control);
    for (const id of index.neededBlockIds) neededBlockIds.add(id);
    for (const id of index.neededParagraphIds) neededParagraphIds.add(id);
  }
  // Recomputed over the MERGED sets, not concatenated from the parts. This token is the
  // per-page geometry memo's key: if it did not move when a furniture control appeared, every
  // page would keep serving the contribution it built before that control existed.
  const neededToken = `${[...neededBlockIds].sort().join(',')};${[...neededParagraphIds]
    .sort()
    .join(',')}`;
  const index: CollectedControlIndex = {
    controls,
    neededBlockIds,
    neededParagraphIds,
    neededToken,
  };
  mergedIndexByBodyIndex.set(indexes[0]!, { indexes, index });
  mergedControlIndexes.set(parts[0]!, { parts, index });
  return index;
}

/**
 * First two non-text story children of `part`, used as dual anchors so editing paragraph 0
 * still hits the anchor-keyed control index via child 1.
 */
export function storyAnchorChildrenOf(
  _part: OoxmlPart,
  storyRoots: readonly { readonly root: OoxmlNode }[]
): readonly OoxmlNode[] {
  const anchors: OoxmlNode[] = [];
  for (const story of storyRoots) {
    if (story.root.kind === 'textValue') continue;
    for (const child of story.root.children) {
      if (child.kind === 'textValue') continue;
      anchors.push(child);
      if (anchors.length >= 2) return anchors;
    }
  }
  return anchors;
}

export interface BoundaryLayoutCarryEntry {
  readonly token: string;
  readonly rawPages: readonly PageRecord[];
  readonly wrappedPages: readonly PageRecord[];
  readonly contentControls: readonly ContentControlBoundaryRecord[];
}

const boundaryCarryByIndex = new WeakMap<CollectedControlIndex, BoundaryLayoutCarryEntry>();

/**
 * Incremental fast path for `attachContentControlBoundaries`: when `index` and `token` are
 * unchanged and only a few pages changed — and neither the replaced nor replacement pages
 * carry any content-control geometry — reuse `contentControls` and all untouched wrapped
 * pages by reference without scanning all 500+ pages or rebuilding every boundary record.
 */
export function tryCarryBoundaryLayout(
  layout: SemanticLayout,
  index: CollectedControlIndex,
  token: string,
  pageHasControls: (page: PageRecord) => boolean
): SemanticLayout | null {
  const prev = boundaryCarryByIndex.get(index);
  if (!prev || prev.token !== token || prev.rawPages.length !== layout.pages.length) return null;
  const changed: number[] = [];
  for (let i = 0; i < layout.pages.length; i += 1) {
    const page = layout.pages[i];
    if (page !== prev.rawPages[i] && page !== prev.wrappedPages[i]) {
      changed.push(i);
      if (changed.length > 8) return null;
    }
  }
  if (changed.length === 0) {
    return {
      ...layout,
      pages: prev.wrappedPages,
      contentControls: prev.contentControls,
      controlContextToken: token,
    };
  }
  for (let c = 0; c < changed.length; c += 1) {
    const idx = changed[c]!;
    if (pageHasControls(prev.rawPages[idx]!) || pageHasControls(layout.pages[idx]!)) return null;
  }
  const nextPages = prev.wrappedPages.slice();
  for (let c = 0; c < changed.length; c += 1) {
    const idx = changed[c]!;
    const raw = layout.pages[idx]!;
    nextPages[idx] =
      raw.contentControls !== undefined && raw.contentControls.length > 0
        ? { ...raw, contentControls: [] }
        : raw;
  }
  boundaryCarryByIndex.set(index, {
    token,
    rawPages: layout.pages,
    wrappedPages: nextPages,
    contentControls: prev.contentControls,
  });
  return {
    ...layout,
    pages: nextPages,
    contentControls: prev.contentControls,
    controlContextToken: token,
  };
}

export function sameGeometryFragments(
  left: readonly ContentControlGeometryFragment[],
  right: readonly ContentControlGeometryFragment[]
): boolean {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    const a = left[index]!;
    const b = right[index]!;
    if (a === b) continue;
    if (a.pageIndex !== b.pageIndex) return false;
    if (
      a.box.x !== b.box.x ||
      a.box.y !== b.box.y ||
      a.box.width !== b.box.width ||
      a.box.height !== b.box.height
    ) {
      return false;
    }
  }
  return true;
}

export function sameBoundaryRecord(
  left: ContentControlBoundaryRecord,
  right: ContentControlBoundaryRecord
): boolean {
  return (
    left.id === right.id &&
    left.alias === right.alias &&
    left.tag === right.tag &&
    left.controlType === right.controlType &&
    left.lock === right.lock &&
    left.effectiveLock === right.effectiveLock &&
    left.placeholder === right.placeholder &&
    left.bound === right.bound &&
    left.nestingDepth === right.nestingDepth &&
    left.level === right.level &&
    left.firstFragmentIndex === right.firstFragmentIndex &&
    sameModelRange(left.range, right.range) &&
    sameGeometryFragments(left.fragments, right.fragments)
  );
}

export function sameBoundaryList(
  left: readonly ContentControlBoundaryRecord[] | undefined,
  right: readonly ContentControlBoundaryRecord[]
): boolean {
  if (!left) return right.length === 0;
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (!sameBoundaryRecord(left[index]!, right[index]!)) return false;
  }
  return true;
}

export function rememberBoundaryLayout(
  index: CollectedControlIndex,
  token: string,
  rawPages: readonly PageRecord[],
  wrappedPages: readonly PageRecord[],
  contentControls: readonly ContentControlBoundaryRecord[]
): void {
  boundaryCarryByIndex.set(index, { token, rawPages, wrappedPages, contentControls });
}
