// How the layout oracle and the work-count tests read a published layout.
//
// The tests ask for pages, the caret, and paint through this interface only. An engine that keeps
// pages another way gives its own reader, and the tests stay as they are.

import { caretAt, type SemanticPosition } from '../../layout/semantic-interaction.ts';
import type { PaginatedSurface } from '../paginated-surface.ts';

export interface PublishedPage {
  /** The page number of the sheet in the stack, from zero. */
  readonly position: number;
  /** The top of the sheet in the stack, in points. */
  readonly top: number;
  /** Everything the page shows, as data. Two equal pages give equal values. */
  readonly content: unknown;
}

export interface PublishedReader {
  /** The revision of the document that the layout shows. */
  readonly revision: number;
  readonly pageCount: number;
  page(position: number): PublishedPage;
  /** Where a caret at `position` paints, or null when the layout does not place it. */
  caret(position: SemanticPosition): unknown;
  /**
   * What a page paints, or null when the page is not painted now. The order of attributes and
   * style declarations, which shows nothing, is left out.
   */
  paint(position: number): string | null;
}

/** Marks a sheet away from the view that stays in the page, and that the browser does not paint. */
export const LEFT_OUT = 'data-docx-rests';

/** The markup of `element` with its attributes and style declarations in one fixed order. */
function markupOf(element: Element): string {
  const attributes = Array.from(element.attributes, ({ name, value }) =>
    name === 'style'
      ? `style=${value
          .split(';')
          .map((declaration) => declaration.trim())
          .filter(Boolean)
          .sort()
          .join(';')}`
      : `${name}=${value}`
  ).sort();
  const content = Array.from(element.childNodes, (node) =>
    node instanceof Element ? markupOf(node) : (node.textContent ?? '')
  );
  return `<${[element.localName, ...attributes].join(' ')}>${content.join('')}</>`;
}

/** Reads the layout that `surface` shows now. Pending work stays pending. */
export function publishedReader(
  surface: PaginatedSurface,
  container: HTMLElement
): PublishedReader {
  const layout = surface.publishedLayout();
  return {
    revision: layout.revision,
    pageCount: layout.pages.length,
    page(position) {
      const { index, box, ...rest } = layout.pages[position]!;
      return {
        position: index,
        top: box.y,
        content: { ...rest, width: box.width, height: box.height },
      };
    },
    caret: (position) => caretAt(layout, position),
    paint(position) {
      const sheet = container.querySelector(`.docx-page[data-page-index="${position}"]`);
      if (!sheet || sheet.hasAttribute(LEFT_OUT)) return null;
      return sheet.querySelector('.docx-page-content') ? markupOf(sheet) : null;
    },
  };
}
