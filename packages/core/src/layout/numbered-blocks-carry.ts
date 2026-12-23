// The numbered paragraphs of each block of a story, carried over an edit.
//
// The counter walk reads numbered paragraphs only. An edit that leaves their sequence as it was,
// such as an Enter in plain text, changes no number, and the blocks it replaced say so.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { storyBlockChange } from './story-roots.ts';

export type NumberedByBlock = readonly (readonly OoxmlElement[])[];

/**
 * The lists for `blocks`, when they came from `before` by an edit that keeps the sequence. Null
 * when it does not, or when nobody recorded the edit. `same` compares two runs of paragraphs.
 */
export function numberedAfterEdit(
  blocks: readonly OoxmlElement[],
  before: { readonly blocks: readonly OoxmlElement[]; readonly numberedByBlock: NumberedByBlock },
  numberedOf: (block: OoxmlElement) => readonly OoxmlElement[],
  same: (now: readonly OoxmlElement[], old: readonly OoxmlElement[]) => boolean
): NumberedByBlock | null {
  const change = storyBlockChange(blocks);
  if (change?.previous.deref() !== before.blocks) return null;
  let numbered: (readonly OoxmlElement[])[] | null = null;
  // From the end, so the places of the earlier splices stay valid.
  for (const { from, to, nextFrom, nextTo } of [...change.splices].reverse()) {
    const old = before.numberedByBlock.slice(from, to);
    const now = blocks.slice(nextFrom, nextTo).map(numberedOf);
    if (!same(now.flat(), old.flat())) return null;
    if (now.length === old.length && [...now, ...old].every(({ length }) => length === 0)) continue;
    numbered ??= before.numberedByBlock.slice();
    numbered.splice(from, to - from, ...now);
  }
  return numbered ?? before.numberedByBlock;
}

/** Whether an edit put as many blocks in each place as it took, so the lists keep their places. */
export function keepsBlockPlaces(
  blocks: readonly OoxmlElement[],
  before: readonly OoxmlElement[]
): boolean {
  const change = storyBlockChange(blocks);
  return (
    change?.previous.deref() === before &&
    change.splices.every(({ from, to, nextFrom, nextTo }) => to - from === nextTo - nextFrom)
  );
}
