// Which fragments show the same at another height.
//
// Most blocks below an edit only move. The flow knows that when it makes their records, so paint
// need not compare the records to find out. Records with one content share a token: it holds for
// any number of versions, and keeps no earlier record alive.

import type { BlockFragmentRecord, LayoutBox } from '../../semantic-records.ts';

const contents = new WeakMap<BlockFragmentRecord, object>();

/** Two heights that are sums over different blocks above differ by their rounding. */
const SAME_HEIGHT_PT = 1e-6;

const sameNumber = (left: number, right: number): boolean =>
  Math.abs(left - right) <= SAME_HEIGHT_PT;

/** The pictures on the lines of a block, each with the place of its line. */
function* picturesOf(block: BlockFragmentRecord): Generator<readonly [LayoutBox, LayoutBox]> {
  if (block.kind === 'table') {
    for (const { cells } of block.rows)
      for (const { blocks } of cells) for (const inside of blocks) yield* picturesOf(inside);
    return;
  }
  const { marker } = block;
  if (marker?.picture) yield [marker.picture.box, block.box];
  for (const { drawings, box } of block.lines)
    for (const { paintBounds } of drawings ?? []) yield [paintBounds, box];
}

/** The pictures of both stand at the same place on their lines, with the same size. */
function samePictures(before: BlockFragmentRecord, after: BlockFragmentRecord): boolean {
  const others = picturesOf(after);
  for (const [old, line] of picturesOf(before)) {
    const next = others.next();
    if (next.done) return false;
    const [now, nowLine] = next.value;
    const stays =
      sameNumber(old.x - line.x, now.x - nowLine.x) &&
      sameNumber(old.y - line.y, now.y - nowLine.y) &&
      sameNumber(old.width, now.width) &&
      sameNumber(old.height, now.height);
    if (!stays) return false;
  }
  return others.next().done === true;
}

/**
 * `after` was made of the same block, lines and neighbours as `before`, for another height on the
 * same page. A block and a picture in it can lose height at the end of the page: such a block has a
 * content of its own.
 */
export function rememberMoved(before: BlockFragmentRecord, after: BlockFragmentRecord): void {
  if (before === after || !sameNumber(before.box.height, after.box.height)) return;
  if (!samePictures(before, after)) return;
  let content = contents.get(before);
  if (!content) contents.set(before, (content = {}));
  contents.set(after, content);
}

/** Whether the flow made both of the same content, so at most their height on the page differs. */
export function sameContent(left: BlockFragmentRecord, right: BlockFragmentRecord): boolean {
  if (left === right) return true;
  const content = contents.get(left);
  return content !== undefined && content === contents.get(right);
}
