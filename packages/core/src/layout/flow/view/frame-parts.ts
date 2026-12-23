// The paragraphs of text frames and the positioned tables among the other fragments of a page.

import type { BlockFragmentRecord, TableFragmentRecord } from '../../semantic-records.ts';
import type { PageContent } from '../page-filler.ts';

/**
 * A frame or a table comes right before the block that anchors it: the first one on the page that
 * the story holds after it. `positionOf` answers the place of a block in the story.
 */
export function withFrames(
  fragments: readonly BlockFragmentRecord[],
  floats: PageContent['floats'],
  positionOf: (block: string) => number
): readonly BlockFragmentRecord[] {
  const frames = floats.flatMap(({ fragment }) => fragment ?? []);
  const inFrames = new Set(floats.flatMap(({ id, inFrame }) => (inFrame ? id : [])));
  if (frames.length === 0) return fragments;
  /** A table can stand behind a frame or another table of its anchor. */
  const anchorOf = (table: TableFragmentRecord): number =>
    positionOf(table.floatingWrap!.anchorId) - 0.5;
  const placeOf = (fragment: BlockFragmentRecord): number =>
    positionOf(fragment.kind === 'table' ? fragment.tableId : fragment.paragraphId);
  const page = [...fragments];
  for (const frame of frames) {
    const isAnchored =
      frame.kind === 'table' && !inFrames.has(frame.tableId) && frame.floatingWrap!.anchorId !== '';
    const own = isAnchored ? anchorOf(frame) : placeOf(frame);
    // Its anchor can be on a later page, and then a later table of that anchor can stand in the run.
    const at = page.findIndex(
      (fragment) =>
        placeOf(fragment) > own ||
        (isAnchored && fragment.kind === 'table' && placeOf(fragment) > positionOf(frame.tableId))
    );
    page.splice(at < 0 ? page.length : at, 0, frame);
  }
  return page;
}
