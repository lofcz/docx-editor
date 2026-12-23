// A block that shows the same at another height on its page.
//
// Paint places the inside of a block relative to it, so the block needs a new top, and what paint
// remembers of a table's inside needs the new records.

import type { BlockFragmentRecord } from '../layout/semantic-records.ts';
import { planMovedTable } from './semantic-paint-table-retention.ts';

/**
 * The writes that take a painted block to the place of `after`, or null when the inside of a
 * table is not at hand. The caller knows that only the height on the page differs.
 */
export function planMovedBlock(
  root: HTMLElement,
  before: BlockFragmentRecord,
  after: BlockFragmentRecord,
  scale: number
): (() => void) | null {
  const inside =
    before.kind === 'table' && after.kind === 'table' ? planMovedTable(root, before, after) : null;
  if (after.kind === 'table' && !inside) return null;
  return () => {
    inside?.();
    if (before.box.y !== after.box.y) root.style.top = `${after.box.y * scale}px`;
  };
}
