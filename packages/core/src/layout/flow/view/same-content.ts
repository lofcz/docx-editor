// Which fragments show the same at another height.
//
// Most blocks below an edit only move. The flow knows that when it makes their records, so paint
// need not compare the records to find out. Records with one content share a token: it holds for
// any number of versions, and keeps no earlier record alive.

import type { BlockFragmentRecord } from '../../semantic-records.ts';

const contents = new WeakMap<BlockFragmentRecord, object>();

/** Two heights that are sums over different blocks above differ by their rounding. */
const SAME_HEIGHT_PT = 1e-6;

function hasPicture(block: BlockFragmentRecord): boolean {
  if (block.kind === 'table') {
    for (const { cells } of block.rows)
      for (const { blocks } of cells)
        for (const inside of blocks) if (hasPicture(inside)) return true;
    return false;
  }
  if (block.marker?.picture) return true;
  for (const { drawings } of block.lines) if (drawings?.length) return true;
  return false;
}

/**
 * `after` was made of the same block, lines and neighbours as `before`, for another height on the
 * same page. A picture has places on the page of its own, and a block can lose height at the end
 * of the page: such a block has a content of its own.
 */
export function rememberMoved(before: BlockFragmentRecord, after: BlockFragmentRecord): void {
  if (before === after || Math.abs(before.box.height - after.box.height) > SAME_HEIGHT_PT) return;
  let content = contents.get(before);
  if (!content) {
    if (hasPicture(before)) return;
    contents.set(before, (content = {}));
  }
  contents.set(after, content);
}

/** Whether the flow made both of the same content, so at most their height on the page differs. */
export function sameContent(left: BlockFragmentRecord, right: BlockFragmentRecord): boolean {
  if (left === right) return true;
  const content = contents.get(left);
  return content !== undefined && content === contents.get(right);
}
