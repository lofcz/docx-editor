// Where whole nodes sit on one page: paragraphs, tables, rows, cells, drawings, equations.
//
// `paragraphRangeRects` answers for words. A host that marks a node as a whole, such as a new
// row or a replaced picture, needs the box layout already gave it. Every story is covered, text
// boxes included, in the same page-content coordinates, so both land in one overlay.

import {
  forEachPageStory,
  forEachStoryDrawing,
  forEachStoryParagraphFragment,
  unionLayoutBoxes,
  type StoryDrawingHost,
} from './semantic-record-queries.ts';
import { headerFooterAnchoredDrawingOrigin } from './header-footer-drawing-origin.ts';
import type { BlockFragmentRecord, LayoutBox, PageRecord } from './semantic-records.ts';

/** What kind of record a {@link PageNodeBox} came from. @public */
export type PageNodeKind = 'paragraph' | 'table' | 'row' | 'cell' | 'drawing' | 'equation';

/** One placement of a node on a page, in page-content points. @public */
export interface PageNodeBox {
  readonly nodeId: string;
  readonly kind: PageNodeKind;
  readonly box: LayoutBox;
  /** Paragraphs only: the lines alone. `box` also holds the spacing around them. */
  readonly lines?: LayoutBox;
}

/**
 * Boxes of the wanted nodes on one page, in every story, in paint order. A node that continues
 * on another page has one box per page. A repeated header row has a box on each page that
 * repeats it. Stories turned inside a rotated text box have none, because an overlay box stays
 * upright. @public
 */
export function pageNodeBoxes(page: PageRecord, wanted: ReadonlySet<string>): PageNodeBox[] {
  const boxes: PageNodeBox[] = [];
  if (wanted.size === 0) return boxes;
  const at = (
    kind: PageNodeKind,
    nodeId: string,
    box: LayoutBox,
    origin: { readonly x: number; readonly y: number },
    lines?: LayoutBox | null
  ): void => {
    if (!wanted.has(nodeId)) return;
    const placed = (from: LayoutBox): LayoutBox => ({
      x: origin.x + from.x - page.contentBox.x,
      y: origin.y + from.y - page.contentBox.y,
      width: from.width,
      height: from.height,
    });
    boxes.push({ nodeId, kind, box: placed(box), ...(lines ? { lines: placed(lines) } : {}) });
  };
  const tables = (
    blocks: readonly BlockFragmentRecord[],
    origin: { readonly x: number; readonly y: number }
  ): void => {
    for (const block of blocks) {
      if (block.kind !== 'table') continue;
      at('table', block.tableId, block.box, origin);
      for (const row of block.rows) {
        at('row', row.id, row.box, origin);
        for (const cell of row.cells) {
          at('cell', cell.id, cell.box, origin);
          tables(cell.blocks, origin);
        }
      }
    }
  };
  forEachPageStory(page, (root) => {
    const drawingOrigin =
      root.story === 'header' || root.story === 'footer'
        ? (drawing: Parameters<typeof headerFooterAnchoredDrawingOrigin>[0]) =>
            headerFooterAnchoredDrawingOrigin(drawing, root.origin, {
              x: page.box.x,
              y: page.box.y,
            })
        : undefined;
    tables(root.host.fragments, root.origin);
    forEachStoryParagraphFragment(
      root.host,
      (fragment, context) => {
        if (context.storyTurns) return;
        if (wanted.has(fragment.paragraphId))
          at(
            'paragraph',
            fragment.paragraphId,
            fragment.box,
            context.storyOrigin,
            unionLayoutBoxes(fragment.lines.map((line) => line.box))
          );
        for (const line of fragment.lines)
          for (const span of line.spans)
            if (span.equation)
              at('equation', span.equation.sourceNodeId, span.box, context.storyOrigin);
      },
      root.origin,
      drawingOrigin
    );
    forEachStoryDrawing(
      root.host,
      (drawing, context) => {
        if (!context.storyTurns) {
          const placed =
            drawing.kind === 'anchoredDrawing' && context.textboxDepth === 0
              ? drawingOrigin?.(drawing)
              : undefined;
          at(
            'drawing',
            drawing.drawingNodeId,
            { ...drawing, ...(placed ? { x: 0, y: 0 } : {}) },
            placed ?? context.storyOrigin
          );
        }
        const story = drawing.textboxStory as StoryDrawingHost | undefined;
        const inner = drawing.textboxStory;
        if (!story || !inner || inner.contentRotation || context.storyTurns) return;
        const origin =
          (drawing.kind === 'anchoredDrawing' && context.textboxDepth === 0
            ? drawingOrigin?.(drawing)
            : undefined) ??
          ({ x: context.storyOrigin.x + drawing.x, y: context.storyOrigin.y + drawing.y } as const);
        tables(story.fragments, {
          x: origin.x + (inner.contentOffset?.x ?? 0),
          y: origin.y + (inner.contentOffset?.y ?? 0),
        });
      },
      root.origin,
      drawingOrigin
    );
  });
  return boxes;
}
