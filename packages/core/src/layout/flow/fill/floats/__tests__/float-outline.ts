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

/**
 * All of a page, rounded, to compare two drivers. Two names are left out: the old driver counts
 * the lines of a paragraph anew where it breaks them again, and the order of frames from the
 * start of their section.
 */
export function shown(value: unknown): unknown {
  if (typeof value === 'number') return Math.round(value * 1000) / 1000;
  if (Array.isArray(value)) return value.map(shown);
  if (!value || typeof value !== 'object') return value;
  return Object.fromEntries(
    Object.entries(value).flatMap(([key, own]) => {
      const isName = key === 'sourceOrder' || (key === 'id' && String(own).startsWith('line:'));
      return own === undefined || isName ? [] : [[key, shown(own)]];
    })
  );
}
