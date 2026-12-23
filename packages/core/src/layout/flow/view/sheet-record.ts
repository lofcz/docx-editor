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
import { mapNoteAreaBoxes } from '../../note-area-boxes.ts';
import type { SheetRecord } from '../layout-reader.ts';

/** A moved box carries the rounding of two sums. Layout works in twentieths of a point. */
const tidy = (points: number): number => Math.round(points * 1e6) / 1e6;

type Same<Value> = (left: Value, right: Value) => boolean;

/** A box of a page as it stands on the sheet, whatever place the driver gave the sheet. */
function onSheet({ box }: PageRecord): (own: LayoutBox) => LayoutBox {
  return ({ x, y, width, height }) => ({ x: tidy(x - box.x), y: tidy(y - box.y), width, height });
}

/** Same size, and the same place on the two sheets. */
function boxOn(before: PageRecord, after: PageRecord): Same<LayoutBox> {
  const [left, right] = [onSheet(before), onSheet(after)];
  return (a, b) => {
    const [was, now] = [left(a), right(b)];
    return (
      was.x === now.x && was.y === now.y && was.width === now.width && was.height === now.height
    );
  };
}

const placedRecords = new WeakMap<PageRecord, SheetRecord>();

/** What a page shows, with its sheet at the origin. The same object for the same page. */
export function sheetOf(page: PageRecord): SheetRecord {
  let sheet = placedRecords.get(page);
  if (sheet) return sheet;
  const place = onSheet(page);
  const { id: _id, index: _index, pageFieldSource: _number, header, footer, ...rest } = page;
  const { footnotes, endnotes } = page;
  sheet = {
    ...rest,
    box: place(page.box),
    contentBox: place(page.contentBox),
    ...(header ? { header: { ...header, box: place(header.box) } } : {}),
    ...(footer ? { footer: { ...footer, box: place(footer.box) } } : {}),
    ...(footnotes ? { footnotes: mapNoteAreaBoxes(footnotes, place) } : {}),
    ...(endnotes ? { endnotes: mapNoteAreaBoxes(endnotes, place) } : {}),
  };
  placedRecords.set(page, sheet);
  return sheet;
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

/** A sheet that only moved can bring its blocks in a new list. */
export const sameBlocks: Same<PageRecord['fragments']> = sameList((left, right) => left === right);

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
function fieldsOn(before: PageRecord, after: PageRecord) {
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
    fragments: sameBlocks,
    // The same object or another sheet: layout hands these on with a sheet that only moves.
    anchoredDrawings: no,
    columnSeparators: no,
    pageBorders: no,
    noteStream: no,
    parityBlank: no,
    hasBodyPageFields: no,
    // Layout can put the same boundaries of an unchanged page in a new list.
    contentControls: sameList((left, right) => left === right),
  } satisfies { readonly [Key in keyof Required<SheetRecord>]: Same<never> };
}

const PLACE: ReadonlySet<string> = new Set([
  'id',
  'index',
  'pageFieldSource',
] satisfies (keyof PageRecord)[]);

/** Whether one field of two sheets shows the same, wherever the sheets stand. */
export function sameOnSheet(
  before: PageRecord,
  after: PageRecord,
  key: keyof SheetRecord
): boolean {
  const [a, b] = [before[key], after[key]];
  if (a === b) return true;
  const same = fieldsOn(before, after) as Readonly<Record<string, Same<never> | undefined>>;
  return a != null && b != null && same[key]?.(a as never, b as never) === true;
}

/** Whether both records show the same sheet. Costs the notes of the page, not its text. */
export function sameSheet(before: PageRecord, after: PageRecord): boolean {
  if (before === after) return true;
  if (!sameBlocks(before.fragments, after.fragments)) return false;
  // A boundary of a control names the pages of the control by index.
  if (before.index !== after.index && before.contentControls?.length) return false;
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
