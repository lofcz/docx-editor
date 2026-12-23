// Where the parts of a page stand on the sheet stack.
//
// A sheet's record says nothing about its place: its boxes are relative to the corner of
// `record.box`. Every reader that needs a height on the stack gets it here.

import type { LayoutBox, PageRecord } from '../../semantic-records.ts';
import type { PageView } from '../layout-reader.ts';

const pageRecords = new WeakMap<PageView['record'], PageRecord>();

/**
 * The record of a page with its id and index, for code that takes a whole `PageRecord`: the same
 * object while the sheet shows the same and keeps its number in the document. The id
 * stays while the content changes or the place moves, so what belongs to one sheet is named by
 * it. The boxes stay relative to the corner of the sheet.
 */
export function sheetPage({ record, id, index }: PageView): PageRecord {
  const last = pageRecords.get(record);
  if (last?.id === id && last.index === index) return last;
  const page = { ...record, id, index };
  pageRecords.set(record, page);
  return page;
}

/** The left edge of the text area on its sheet. */
export const contentLeftOf = ({ record }: PageView): number => record.contentBox.x - record.box.x;

/** The top of the text area on the sheet stack. */
export const contentTopOf = ({ top, record }: PageView): number =>
  top + record.contentBox.y - record.box.y;

/** A box of the page's record, in its place on the stack. */
export function onStack({ top, record }: PageView, { x, y, ...size }: LayoutBox): LayoutBox {
  return { x: x - record.box.x, y: y - record.box.y + top, ...size };
}

/** A point on the stack, relative to the text area of a page. */
export function inContent(
  page: PageView,
  point: { readonly x: number; readonly y: number }
): { readonly x: number; readonly y: number } {
  return { x: point.x - contentLeftOf(page), y: point.y - contentTopOf(page) };
}

/** A point on the stack in the coordinates of the page's record. */
export function onRecord(
  { top, record }: PageView,
  point: { readonly x: number; readonly y: number }
): { readonly x: number; readonly y: number } {
  return { x: point.x + record.box.x, y: point.y - top + record.box.y };
}
