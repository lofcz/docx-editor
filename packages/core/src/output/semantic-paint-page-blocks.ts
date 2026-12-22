// The parts of a retained sheet that follow its blocks: their order and the change bars.

import type { PageRecord } from '../layout/semantic-records.ts';
import type { ResolvedRevisionMarkup } from '../contracts/revision-markup.ts';
import type { RevisionStyleContext } from './revision-presentation.ts';
import { reconcilePageChangeBars, type ChangeBarsMode } from './semantic-paint-change-bars.ts';

const COLUMN_SEPARATOR_CLASS = 'docx-column-separator';

/**
 * Put the block elements of one page in order, exactly as the container does with pages.
 *
 * The column separators are painted ahead of the blocks and are covered by the record
 * comparison of the caller, so they are left where they are rather than being re-created.
 * A caret or other host element inside the page belongs to its host and stays too.
 */
export function reconcilePageBlocks(content: HTMLElement, elements: readonly HTMLElement[]): void {
  const kept = new Set<HTMLElement>(elements);
  let child = content.firstChild;
  while (child) {
    const next = child.nextSibling;
    const element = child as HTMLElement;
    if (
      !kept.has(element) &&
      element.classList?.contains(COLUMN_SEPARATOR_CLASS) !== true &&
      !element.hasAttribute?.('data-docx-caret') &&
      !element.hasAttribute?.('data-docx-host-ui')
    ) {
      child.remove();
    }
    child = next;
  }
  let cursor = content.firstChild;
  while (cursor && (cursor as HTMLElement).classList?.contains(COLUMN_SEPARATOR_CLASS)) {
    cursor = cursor.nextSibling;
  }
  for (const element of elements) {
    if (element === cursor) {
      cursor = cursor.nextSibling;
      continue;
    }
    content.insertBefore(element, cursor);
  }
}

/** Reconcile the change bars of one retained page with the paint context it is painted in. */
export function reconcileSheetChangeBars(
  document: Document,
  element: HTMLElement,
  page: PageRecord,
  options: {
    readonly scale: number;
    readonly changeBars: ChangeBarsMode;
    readonly changeBarsToggle: boolean;
    readonly revisionMarkup?: ResolvedRevisionMarkup;
    readonly facingPages?: boolean;
    readonly revisionStyles?: RevisionStyleContext;
  }
): void {
  reconcilePageChangeBars(
    document,
    element,
    page,
    options.scale,
    options.changeBars,
    options.changeBarsToggle,
    options.revisionMarkup,
    options.facingPages,
    options.revisionStyles
  );
}
