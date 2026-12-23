// What one sheet shows, apart from its place in the document.
//
// The old driver writes index, top and number into every page record, so a sheet that only moved
// comes back as another object. Here two such records are recognised as the same sheet.

import type {
  HeaderFooterStoryRecord,
  LayoutBox,
  NoteAreaRecord,
  PageRecord,
} from '../../semantic-records.ts';
import type { SheetRecord } from '../layout-reader.ts';

/** Moved boxes carry the rounding of two sums; layout works in twentieths of a point. */
const ROUNDING = 1e-6;

const near = (left: number, right: number): boolean => Math.abs(left - right) <= ROUNDING;

type Same<Value> = (left: Value, right: Value) => boolean;

/** Same size, and the same place on the two sheets. */
function boxOn(before: SheetRecord, after: SheetRecord): Same<LayoutBox> {
  const dx = after.box.x - before.box.x;
  const dy = after.box.y - before.box.y;
  return (left, right) =>
    left.width === right.width &&
    left.height === right.height &&
    near(left.x + dx, right.x) &&
    near(left.y + dy, right.y);
}

/** Equal in every own field: `box` by its place on the sheet, the rest by `same` or identity. */
function sameFields<Value extends object>(
  left: Value | undefined,
  right: Value | undefined,
  same: { readonly [Key in keyof Value]?: Same<never> }
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  const keys = Object.keys(left) as (keyof Value)[];
  if (keys.length !== Object.keys(right).length) return false;
  return keys.every((key) => {
    const [a, b] = [left[key], right[key]];
    return a === b || (a != null && b != null && same[key]?.(a as never, b as never) === true);
  });
}

function sameList<Item>(same: Same<Item>): Same<readonly Item[]> {
  return (left, right) =>
    left.length === right.length && left.every((item, index) => same(item, right[index]!));
}

function sameStory(box: Same<LayoutBox>): Same<HeaderFooterStoryRecord | undefined> {
  return (left, right) => sameFields(left, right, { box });
}

/** Notes keep their fragments when their sheet moves. Only the boxes around them are new. */
function sameNotes(box: Same<LayoutBox>): Same<NoteAreaRecord | undefined> {
  const separator: Same<NoteAreaRecord['separator']> = (left, right) =>
    sameFields(left, right, { box });
  return (left, right) =>
    sameFields(left, right, {
      box,
      separator,
      continuationNotice: separator,
      laterSeparators: sameList(separator),
      notes: sameList<NoteAreaRecord['notes'][number]>((a, b) => sameFields(a, b, { box })),
    });
}

/** How two sheets are compared, field by field. A new field is a type error until it is here. */
function fieldsOn(before: SheetRecord, after: SheetRecord) {
  const box = boxOn(before, after);
  const no = (): false => false;
  return {
    box: (left: LayoutBox, right: LayoutBox) =>
      left.width === right.width && left.height === right.height,
    contentBox: box,
    header: sameStory(box),
    footer: sameStory(box),
    footnotes: sameNotes(box),
    endnotes: sameNotes(box),
    // The same object or another sheet: layout hands these on with a sheet that only moves.
    fragments: no,
    anchoredDrawings: no,
    columnSeparators: no,
    pageBorders: no,
    noteStream: no,
    parityBlank: no,
    hasBodyPageFields: no,
    // A boundary lists the pages of its control by index, so it is another one on a moved sheet.
    contentControls: no,
  } satisfies { readonly [Key in keyof Required<SheetRecord>]: Same<never> };
}

const PLACE: ReadonlySet<string> = new Set([
  'id',
  'index',
  'pageFieldSource',
] satisfies (keyof PageRecord)[]);

/** Whether both records show the same sheet. Costs the notes of the page, not its text. */
export function sameSheet(before: PageRecord, after: PageRecord): boolean {
  if (before === after) return true;
  if (before.fragments !== after.fragments) return false;
  const same = fieldsOn(before, after) as Readonly<Record<string, Same<never> | undefined>>;
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
    if (PLACE.has(key)) continue;
    const a = before[key as keyof PageRecord];
    const b = after[key as keyof PageRecord];
    if (a === b) continue;
    if (a == null || b == null || !same[key]?.(a as never, b as never)) return false;
  }
  return true;
}
