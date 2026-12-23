// What a layout shares with the one before it when only the lines of a paragraph changed.
//
// A text that leaves every line in its place moves no box: pages, tables, controls and the other
// paragraphs stand where they stood. A reader of places or of anything but that text keeps its
// answer while the frame is the same.

import { sameGeometryFragments } from './content-control-boundary-parts.ts';
import type {
  BlockFragmentRecord,
  ContentControlBoundaryRecord,
  LayoutBox,
  PageRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
  TableFragmentRecord,
} from './semantic-records.ts';

const frames = new WeakMap<SemanticLayout, object>();

/** The same object for layouts that differ in the lines of paragraphs alone. */
export function layoutFrame(layout: SemanticLayout): object {
  let frame = frames.get(layout);
  if (!frame) frames.set(layout, (frame = {}));
  return frame;
}

/** `next` is `previous` with other lines in the same places. */
export function keepLayoutFrame(previous: SemanticLayout, next: SemanticLayout): void {
  frames.set(next, layoutFrame(previous));
}

const sameBox = (left: LayoutBox, right: LayoutBox): boolean =>
  left === right ||
  (left.x === right.x &&
    left.y === right.y &&
    left.width === right.width &&
    left.height === right.height);

/** Whether both lists are as long and each pair is the same or `stands`. */
const inPairs = <T>(
  left: readonly T[] | undefined,
  right: readonly T[] | undefined,
  stands: (left: T, right: T) => boolean
): boolean =>
  left === right ||
  (left?.length === right?.length &&
    (left ?? []).every((one, at) => one === right![at] || stands(one, right![at]!)));

/** Text that leaves its paragraph moves the bounds of a control around it. */
const keepsInside = ({ box, lines }: ParagraphFragmentRecord): boolean =>
  lines.every(
    ({ drawings, spans }) =>
      !drawings?.length &&
      spans.every(
        ({ equation, box: { x, width } }) =>
          !equation && x >= box.x && x + width <= box.x + box.width
      )
  );

const paragraphStands = (left: ParagraphFragmentRecord, right: ParagraphFragmentRecord): boolean =>
  left.paragraphId === right.paragraphId &&
  sameBox(left.box, right.box) &&
  inPairs(left.lines, right.lines, (was, now) => sameBox(was.box, now.box)) &&
  keepsInside(left) &&
  keepsInside(right);

const tableStands = (left: TableFragmentRecord, right: TableFragmentRecord): boolean =>
  left.tableId === right.tableId &&
  sameBox(left.box, right.box) &&
  inPairs(
    left.rows,
    right.rows,
    (was, now) =>
      was.id === now.id &&
      sameBox(was.box, now.box) &&
      inPairs(
        was.cells,
        now.cells,
        (one, other) =>
          one.id === other.id &&
          sameBox(one.box, other.box) &&
          inPairs(one.blocks, other.blocks, blockStands)
      )
  );

const blockStands = (left: BlockFragmentRecord, right: BlockFragmentRecord): boolean =>
  left.kind === 'paragraph'
    ? right.kind === 'paragraph' && paragraphStands(left, right)
    : right.kind === 'table' && tableStands(left, right);

const controlStands = (
  left: ContentControlBoundaryRecord,
  right: ContentControlBoundaryRecord
): boolean => left.id === right.id && sameGeometryFragments(left.fragments, right.fragments);

/** What the pages have beside their text, which is compared by what it says. */
const OWN_CHECK = new Set<keyof PageRecord>(['fragments', 'contentControls', 'box', 'contentBox']);

const pageStands = (left: PageRecord, right: PageRecord): boolean => {
  const keys = new Set([...Object.keys(left), ...Object.keys(right)]) as Set<keyof PageRecord>;
  for (const key of keys) if (!OWN_CHECK.has(key) && left[key] !== right[key]) return false;
  return (
    sameBox(left.box, right.box) &&
    sameBox(left.contentBox, right.contentBox) &&
    inPairs(left.fragments, right.fragments, blockStands) &&
    inPairs(left.contentControls, right.contentControls, controlStands)
  );
};

/** `next` shares the frame of `previous` when nothing on its pages left its place. */
export function keepFrameInPlace(previous: SemanticLayout, next: SemanticLayout): void {
  if (previous !== next && inPairs(previous.pages, next.pages, pageStands))
    keepLayoutFrame(previous, next);
}
