// What the tests of floats store of a page: its outline, and where its pictures and frames stand.

import type { PageRecord, SemanticLayout } from '../../../../semantic-records.ts';
import { pageOutline } from '../../../__tests__/page-outline.ts';

const boxOf = ({ x, y, width, height }: PageRecord['box']) => [x, y, width, height];

const floatsOf = ({ anchoredDrawings = [], fragments }: PageRecord) => ({
  pictures: anchoredDrawings.map((drawing) => [
    drawing.drawingNodeId.replace(/^.*#/, ''),
    ...boxOf(drawing),
  ]),
  frames: fragments.flatMap((fragment) =>
    fragment.kind === 'paragraph' && fragment.positionedFrame
      ? [boxOf(fragment.positionedFrame.box)]
      : []
  ),
});

export const outlineWithFloats = (layout: SemanticLayout): unknown => ({
  pages: pageOutline(layout),
  floats: layout.pages.map(floatsOf),
});
