// The paragraphs of text frames among the other fragments of a page.

import type { BlockFragmentRecord } from '../../semantic-records.ts';
import type { PageContent } from '../page-filler.ts';

/**
 * A frame comes right before the block that anchors it: the first one on the page that the story
 * holds after the frame. `positionOf` answers the place of a block in the story.
 */
export function withFrames(
  fragments: readonly BlockFragmentRecord[],
  floats: PageContent['floats'],
  positionOf: (block: string) => number
): readonly BlockFragmentRecord[] {
  const frames = floats.flatMap(({ fragment }) => fragment ?? []);
  if (frames.length === 0) return fragments;
  const placeOf = (fragment: BlockFragmentRecord): number =>
    positionOf(fragment.kind === 'table' ? fragment.tableId : fragment.paragraphId);
  const page = [...fragments];
  for (const frame of frames) {
    const at = page.findIndex((fragment) => placeOf(fragment) > placeOf(frame));
    page.splice(at < 0 ? page.length : at, 0, frame);
  }
  return page;
}
