// Which children an edit changed.
//
// An edit replaces one node and rebuilds its ancestors. Each rebuilt ancestor shares every other
// child with the list it had, so a reader that keeps an answer per child only needs the changed
// ones. Finding them by comparing two lists costs the width of the parent, and w:body (CT_Body,
// ECMA-376 Part 1, 17.2.2) of a long document has thousands of children. The edit knows the
// place, so it records it here.

import type { OoxmlNode } from './ooxml-tree.ts';
import { weakRefOf, type WeakRefOf } from './weak-ref.ts';

type Children = readonly OoxmlNode[];

/** `next` is `previous` with another node at `index`. */
interface ChildEdit {
  /** Weakly: a list must not keep every earlier list of the document. */
  readonly previous: WeakRefOf<Children>;
  readonly index: number;
}

/** Shorter lists are compared: that costs less than an entry. */
const MIN_RECORDED_CHILDREN = 64;
/** A reader further behind than this compares the lists. */
const MAX_FOLLOWED_EDITS = 64;

const edits = new WeakMap<Children, ChildEdit>();

/** Record that `next` is `previous` with another node at `index` and the same length. */
export function recordChildEdit(previous: Children, next: Children, index: number): void {
  if (next.length < MIN_RECORDED_CHILDREN || next.length !== previous.length) return;
  edits.set(next, { previous: weakRefOf(previous), index });
}

/** The places of the edits that lead from `from` to `to`, or undefined when none are known. */
function recordedPlaces(from: Children, to: Children): Set<number> | undefined {
  const places = new Set<number>();
  let list: Children | undefined = to;
  for (let step = 0; step < MAX_FOLLOWED_EDITS; step += 1) {
    const edit: ChildEdit | undefined = edits.get(list);
    if (!edit) return undefined;
    places.add(edit.index);
    list = edit.previous.deref();
    if (list === from) return places;
    if (!list) return undefined;
  }
  return undefined;
}

/**
 * The indexes at which `next` holds another node than `previous`, in order. Undefined when the
 * lengths differ or when more than `limit` children changed.
 *
 * Recorded edits answer without reading the lists, in both directions, so an undo is as cheap as
 * the edit. Lists without a record are compared.
 */
export function changedChildren(
  previous: Children,
  next: Children,
  limit: number
): readonly number[] | undefined {
  if (previous === next) return [];
  if (previous.length !== next.length) return undefined;
  const places = recordedPlaces(previous, next) ?? recordedPlaces(next, previous);
  if (places) {
    const changed = [...places].filter((index) => previous[index] !== next[index]);
    return changed.length > limit ? undefined : changed.sort((a, b) => a - b);
  }
  const changed: number[] = [];
  for (let index = 0; index < next.length; index += 1) {
    if (previous[index] === next[index]) continue;
    if (changed.length >= limit) return undefined;
    changed.push(index);
  }
  return changed;
}
