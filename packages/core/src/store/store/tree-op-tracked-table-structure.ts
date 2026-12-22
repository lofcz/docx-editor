// The tracked forms of the table structure ops. An op without a revision, or one inside the
// author's own inserted table, has none: `applyTableStructureOp` applies it as it is.
import type { EditOptions } from '../package/ooxml-edit.ts';
import type { OoxmlPart } from '../package/ooxml-tree.ts';
import { applyTableStructureOp, type TableStructureOp } from './tree-op-apply-tables.ts';
import { applyTrackedTableColumnOp } from './tree-op-tracked-table-columns.ts';
import {
  applyTrackedMergeTableCells,
  applyTrackedSplitTableCell,
  joinsTableInsertion,
} from './tree-op-tracked-table-merges.ts';
import {
  applyTrackedTablePropertyOp,
  isTablePropertyOp,
} from './tree-op-tracked-table-properties.ts';
import type { TreeDocOp, TreeOpResult } from './tree-op-types.ts';

/** The result of a tracked table op, or null when the op has no tracked form of its own. */
export function applyTrackedTableStructureOp(
  part: OoxmlPart,
  op: TableStructureOp,
  options: EditOptions | undefined,
  apply: (part: OoxmlPart, op: TreeDocOp, options?: EditOptions) => TreeOpResult
): TreeOpResult | null {
  const run = (current: OoxmlPart, next: TreeDocOp) => apply(current, next, options);
  if (isTablePropertyOp(op) && op.revision !== undefined)
    return applyTrackedTablePropertyOp(part, { ...op, revision: op.revision }, run, options);
  if ((op.op === 'insertTableColumn' || op.op === 'deleteTableColumn') && op.revision)
    return applyTrackedTableColumnOp(
      part,
      { ...op, revision: op.revision },
      (current, column) => applyTableStructureOp(current, column, options),
      options
    );
  if (op.op === 'mergeTableCells' && op.revision && !joinsTableInsertion(part, op))
    return applyTrackedMergeTableCells(part, { ...op, revision: op.revision }, run, run, options);
  if (op.op === 'splitTableCell' && op.revision && !joinsTableInsertion(part, op))
    return applyTrackedSplitTableCell(part, { ...op, revision: op.revision }, run, options);
  return null;
}
