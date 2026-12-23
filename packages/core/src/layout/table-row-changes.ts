// Which rows of a table differ between two readings of it.
//
// A table is read again after every edit. Rows that resolve to the same values keep their boxes and
// the pages that hold them (`boxes/table-memory.ts`).

import { holdsNestedTable } from './table-flow-structure.ts';
import { hasTableMerge } from './table-border-probe.ts';
import type { SemanticTableRow, SemanticTableStructure } from './semantic-table.ts';

/** Whether two readings of a row resolve to the same row. */
export const sameTableRow = (a: SemanticTableRow, b: SemanticTableRow): boolean => sameValue(a, b);

/** Equal values: identical, or arrays and plain objects with equal entries. */
function sameValue(a: unknown, b: unknown, depth = 0): boolean {
  if (a === b) return true;
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null)
    return Number.isNaN(a) && Number.isNaN(b);
  if (depth > 32) return false;
  if (Array.isArray(a)) {
    if (!Array.isArray(b) || a.length !== b.length) return false;
    for (let index = 0; index < a.length; index += 1)
      if (!sameValue(a[index], b[index], depth + 1)) return false;
    return true;
  }
  if (
    Object.getPrototypeOf(a) !== Object.prototype ||
    Object.getPrototypeOf(b) !== Object.prototype
  )
    return false;
  const left = a as Record<string, unknown>;
  const right = b as Record<string, unknown>;
  let keys = 0;
  for (const key in left) {
    keys += 1;
    if (!Object.hasOwn(right, key) || !sameValue(left[key], right[key], depth + 1)) return false;
  }
  for (const _key in right) keys -= 1;
  return keys === 0;
}

/**
 * The index of the first row that `after` paginates differently from `before`: -1 when the
 * table-level structure or a table-wide fact differs, `Infinity` when nothing does. A missing
 * row differs from a present one, so a row added or removed at the end counts too.
 */
function firstChangedRow(before: SemanticTableStructure, after: SemanticTableStructure): number {
  if (before === after) return Number.POSITIVE_INFINITY;
  if (
    hasTableMerge(before) !== hasTableMerge(after) ||
    holdsNestedTable(before) !== holdsNestedTable(after)
  )
    return -1;
  const { rows: beforeRows, ...beforeFrame } = before;
  const { rows: afterRows, ...afterFrame } = after;
  if (!sameValue(beforeFrame, afterFrame)) return -1;
  const count = Math.max(beforeRows.length, afterRows.length);
  for (let index = 0; index < count; index += 1)
    if (beforeRows[index] !== afterRows[index] && !sameValue(beforeRows[index], afterRows[index]))
      return index;
  return Number.POSITIVE_INFINITY;
}

/** Rows `[first, last]` that two readings of a table do not share. */
export interface ChangedRows {
  readonly first: number;
  readonly last: number;
}

/**
 * The rows that `after` paginates differently from `before`, or null when nothing differs. All
 * rows, when a table-wide fact differs; all rows from the first other one on, when their number
 * does, because the later rows have other places.
 */
export function changedRows(
  before: SemanticTableStructure,
  after: SemanticTableStructure
): ChangedRows | null {
  const first = firstChangedRow(before, after);
  if (first === Number.POSITIVE_INFINITY) return null;
  let last = after.rows.length - 1;
  if (first < 0 || before.rows.length !== after.rows.length)
    return { first: Math.max(0, first), last: Number.POSITIVE_INFINITY };
  for (; last > first; last -= 1) {
    const [old, row] = [before.rows[last], after.rows[last]];
    if (old !== row && !sameValue(old, row)) break;
  }
  return { first, last };
}
