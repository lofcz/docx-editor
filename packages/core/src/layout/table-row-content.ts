// Which rows of a table show the same at another place.
//
// A row that only moved is a copy of a row that layout has already (`TableRowBoxes`, `shiftBlocks`).
// Layout knows that when it makes the copy, so paint need not compare cells and lines to find out.
// Records of one content share an object: it holds for any number of versions, and keeps no
// record alive.

import type { TableRowFragmentRecord } from './semantic-records.ts';

/** What the end of a page gives a row: its height, the rules of its cells and where their text starts. */
type Finish = ReturnType<typeof finishOf>;

interface RowContent {
  /** What the row became with each finish, the last one at the end. */
  finished?: readonly { readonly finish: Finish; readonly content: RowContent }[];
}

/** A row stands first, last, between others, or below a repeated header. */
const FINISHES = 5;

/** Two places that are sums over different rows above differ by their rounding. */
const SAME_PLACE_PT = 1e-6;

const contents = new WeakMap<TableRowFragmentRecord, RowContent>();

function contentOf(row: TableRowFragmentRecord): RowContent {
  let content = contents.get(row);
  if (!content) contents.set(row, (content = {}));
  return content;
}

/** Equal plain data, with numbers that may differ by their rounding. */
function alike(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (typeof left === 'number' && typeof right === 'number')
    return Math.abs(left - right) <= SAME_PLACE_PT;
  if (typeof left !== 'object' || typeof right !== 'object' || !left || !right) return false;
  const [mine, others] = [Object.entries(left), right as Readonly<Record<string, unknown>>];
  return (
    Array.isArray(left) === Array.isArray(right) &&
    mine.length === Object.keys(right).length &&
    mine.every(([key, value]) => Object.hasOwn(others, key) && alike(value, others[key]))
  );
}

/** All of a finished row but its text, with places in the row instead of on the page. */
function finishOf({ box, cells, ...row }: TableRowFragmentRecord) {
  return {
    ...row,
    // The number of the row in its table, and what the table paints below its rows.
    rowIndex: 0,
    spacingShading: undefined,
    spacingFrame: undefined,
    height: box.height,
    cells: cells.map(({ blocks, box: { x, y, width, height }, borders, ...cell }) => ({
      ...cell,
      ...{ left: x - box.x, top: y - box.y, width, height },
      ...{ blocks: blocks.length, textTop: blocks[0] ? blocks[0].box.y - y : 0 },
      // Paint draws the strokes, not the segments they come from.
      borders: borders && { ...borders, edgeSegments: undefined },
    })),
  };
}

/** From here on, the copies of `row` are known to show the same. */
export function rememberRow(row: TableRowFragmentRecord): void {
  contentOf(row);
}

/** `after` is `before` at another height. */
export function rememberMovedRow(
  before: TableRowFragmentRecord,
  after: TableRowFragmentRecord
): void {
  contents.set(after, contentOf(before));
}

/** `after` is `before` with its final height and rules, and its text where they leave it. */
export function rememberFinishedRow(
  before: TableRowFragmentRecord,
  after: TableRowFragmentRecord
): void {
  const content = contents.get(before);
  if (!content || before === after) return;
  const finish = finishOf(after);
  const { finished = [] } = content;
  const known = finished.find((other) => alike(other.finish, finish));
  if (!known) content.finished = [...finished.slice(1 - FINISHES), { finish, content: {} }];
  contents.set(after, (known ?? content.finished!.at(-1)!).content);
}

/** Whether both show the same, so that at most their place differs. */
export function sameRowContent(
  left: TableRowFragmentRecord,
  right: TableRowFragmentRecord
): boolean {
  if (left === right) return true;
  const content = contents.get(left);
  return content !== undefined && content === contents.get(right);
}
