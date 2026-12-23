// A jump to sheets that stand in the page.
//
// The surface keeps the sheets that were near the view last. When the view comes back, they are
// there. After a key the browser leaves out what is in them, and then they have to be shown.

import type { SemanticLayout } from '@docx-editor.dev/core/layout';
import type { SheetRecord } from '../layout/flow/layout-reader.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import { finished, leaveSheetOut, retainedPageAt } from '../output/semantic-paint-retained.ts';

/** What the finished sheet at a page index shows, or undefined when none stands there. */
export function shownRecord(root: HTMLElement, index: number): SheetRecord | undefined {
  const sheet = retainedPageAt(root, index);
  return sheet?.materialized && finished(sheet) ? sheet.view.record : undefined;
}

/** Makes the browser paint a sheet that it leaves out. */
export function showSheet(root: HTMLElement, index: number): void {
  const sheet = retainedPageAt(root, index);
  if (sheet) leaveSheetOut(sheet, false);
}

/**
 * Shows the sheets `inView` when all of them stand finished with what `layout` shows.
 * Answers false, and changes nothing, when one of them has to be painted.
 */
export function showStandingSheets(
  root: HTMLElement,
  layout: SemanticLayout,
  inView: ReadonlySet<number>
): boolean {
  const pages = pagesOf(layout);
  const sheets = [...inView].map((index) => {
    const sheet = retainedPageAt(root, index);
    const isCurrent = sheet?.materialized && sheet.view.record === pages.page(index)?.record;
    return isCurrent && finished(sheet) ? sheet : null;
  });
  if (sheets.length === 0 || sheets.includes(null)) return false;
  for (const sheet of sheets) leaveSheetOut(sheet!, false);
  return true;
}
