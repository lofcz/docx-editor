// Which parts a boundary pass collects controls from, and the index over their controls.
//
// A control lives in the part that DECLARES it, and a header is a different part from the
// body. The pass used to derive boundaries from the body part alone, so a control in a header
// was never collected: it had no geometry, and its outline could neither draw nor hit-test.
//
// Extracted from `content-control-boundary-layout.ts` to keep it under the line cap. Pure
// functions over parts and layouts, with no page geometry.

import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type {
  ContentControlGeometryFragment,
  LayoutBox,
  SemanticLayout,
} from './semantic-records.ts';
import { changedRun, withRun, type BlockRun } from './block-run.ts';
import {
  collectedControlIndexOf,
  sameControl,
  type CollectedControl,
} from './content-control-collection.ts';
import { ControlPlaces } from './content-control-places.ts';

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
  const parts = new Set<OoxmlPart>([part]);
  for (const { header, footer } of layout.pages) {
    if (header?.part) parts.add(header.part);
    if (footer?.part) parts.add(footer.part);
  }
  return [...parts];
}

/** The controls of every story part that a layout draws, and the blocks they stand on. */
export interface ControlIndex {
  /** Tells an index from every other one, for the pages that were read with it. */
  readonly version: number;
  readonly lists: readonly (readonly CollectedControl[])[];
  readonly controls: readonly CollectedControl[];
  /** How many of the controls are the body's. The others stand on every page of their story. */
  readonly inBody: number;
  /** `controlIndexOver` gives an index back with its own, also when a later one moved them on. */
  holders: Holders;
}

/**
 * The list that holds each block of a block control, and each paragraph with inline controls.
 * An edit moves them on in place, so they answer for the newest index (`version`).
 */
export interface Holders {
  readonly blocks: Map<string, readonly CollectedControl[]>;
  readonly paragraphs: Map<string, readonly CollectedControl[]>;
  readonly places: ControlPlaces;
  version: number;
}

/** What differs between two indexes. */
export interface ControlChange {
  /** The run of lists, as places in the controls of each index. */
  readonly run: BlockRun;
  /** Blocks and paragraphs that only the later one asks for. */
  readonly come: ReadonlySet<string>;
}

function addTo(holders: Holders, list: readonly CollectedControl[]): void {
  for (const { blockIds, paragraphId } of list) {
    for (const id of blockIds) holders.blocks.set(id, list);
    if (paragraphId !== undefined) holders.paragraphs.set(paragraphId, list);
  }
}

function holdersOf(
  lists: readonly (readonly CollectedControl[])[],
  controls: readonly CollectedControl[],
  version: number
): Holders {
  const places = new ControlPlaces(controls);
  const holders: Holders = { blocks: new Map(), paragraphs: new Map(), places, version };
  for (const list of lists) addTo(holders, list);
  return holders;
}

/** The holders of `index` itself. An undo can go on from an index that a later one was made from. */
function ownHolders(index: ControlIndex): Holders {
  if (index.holders.version !== index.version)
    index.holders = holdersOf(index.lists, index.controls, index.version);
  return index.holders;
}

/** What the lists `[from, to)` ask for, by its place in {@link Holders}. */
function idsOf(lists: readonly (readonly CollectedControl[])[], from: number, to: number) {
  const ids = { blocks: new Set<string>(), paragraphs: new Set<string>(), controls: 0 };
  for (let at = from; at < to; at += 1)
    for (const { blockIds, paragraphId } of lists[at]!) {
      ids.controls += 1;
      for (const id of blockIds) ids.blocks.add(id);
      if (paragraphId !== undefined) ids.paragraphs.add(paragraphId);
    }
  return ids;
}

/** Drop from `holders` what no list holds now, and add to `come` what none held before. */
function moveOn(
  holders: Map<string, unknown>,
  old: ReadonlySet<string>,
  now: ReadonlySet<string>,
  come: Set<string>
): void {
  for (const id of old) if (!now.has(id)) holders.delete(id);
  for (const id of now) if (!old.has(id)) come.add(id);
}

/** Whether the lists that differ say the same of the same controls, as after a letter in one. */
function saySame(
  old: readonly (readonly CollectedControl[])[],
  now: readonly (readonly CollectedControl[])[],
  from: number,
  before: number,
  after: number
): boolean {
  if (before !== after) return false;
  for (let at = from; at < after; at += 1) {
    const [left, right] = [old[at]!, now[at]!];
    if (left.length !== right.length) return false;
    for (let each = 0; each < left.length; each += 1)
      if (!sameControl(left[each]!, right[each]!)) return false;
  }
  return true;
}

let lastVersion = 0;

/**
 * The controls of `parts`, and how they differ from `last`. An edit changes the list of one
 * top-level block, so the rest is taken from `last` as it is. A block has one place in the
 * story, so an id of a changed list is in no other one.
 */
export function controlIndexOver(
  parts: readonly OoxmlPart[],
  last: ControlIndex | undefined
): { readonly index: ControlIndex; readonly change: ControlChange | null } {
  const own = parts.map((part) => collectedControlIndexOf(part));
  const lists = own.length === 1 ? own[0]!.lists : own.flatMap((part) => part.lists);
  const inBody = own[0]!.count;
  const { from, before, after } = changedRun(last?.lists ?? [], lists);
  if (last && last.inBody === inBody && saySame(last.lists, lists, from, before, after)) {
    ownHolders(last);
    return { index: last, change: null };
  }
  const version = (lastVersion += 1);
  if (!last) {
    const controls = lists.flat();
    const index = {
      version,
      lists,
      controls,
      inBody,
      holders: holdersOf(lists, controls, version),
    };
    return { index, change: null };
  }
  const holders = ownHolders(last);
  const [old, now] = [idsOf(last.lists, from, before), idsOf(lists, from, after)];
  const come = new Set<string>();
  moveOn(holders.blocks, old.blocks, now.blocks, come);
  moveOn(holders.paragraphs, old.paragraphs, now.paragraphs, come);
  for (let at = from; at < after; at += 1) addTo(holders, lists[at]!);
  // The first control of a list stands right behind those of the lists before it.
  let next = from;
  while (next < last.lists.length && last.lists[next]!.length === 0) next += 1;
  const first =
    next < last.lists.length ? last.controls.indexOf(last.lists[next]![0]!) : last.controls.length;
  const run = { from: first, before: first + old.controls, after: first + now.controls };
  const controls = withRun(last.controls, run.from, run.before, lists.slice(from, after).flat());
  holders.places.follow(last.controls, controls, run);
  holders.version = version;
  return { index: { version, lists, controls, inBody, holders }, change: { run, come } };
}

export const sameLayoutBox = (a: LayoutBox | undefined, b: LayoutBox | undefined): boolean =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    a.x === b.x &&
    a.y === b.y &&
    a.width === b.width &&
    a.height === b.height);

/** Whether two fragment lists draw and hit-test the same, so a record can be reused. */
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
    if (!sameLayoutBox(a.box, b.box) || !sameLayoutBox(a.paintBox, b.paintBox)) return false;
  }
  return true;
}
