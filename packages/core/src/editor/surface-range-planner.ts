// The range deletion plan a host reads before it writes.

import type { TreeDocOp } from '@docx-editor.dev/core/store';
import type { SurfaceRangeEditOps } from './surface-range-edit.ts';

/** Compose native range reads with the live surface's ordinary attribution rules. */
export function attributedRangePlanner(
  plan: SurfaceRangeEditOps['deleteRangePlan'],
  attribute: (ops: readonly TreeDocOp[]) => readonly TreeDocOp[]
): SurfaceRangeEditOps['deleteRangePlan'] {
  return (range) => {
    const planned = plan(range);
    return { ...planned, ops: attribute(planned.ops) };
  };
}
