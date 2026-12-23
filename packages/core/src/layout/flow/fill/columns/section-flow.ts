// What the pages of each section need to know of it, from the section properties of the story.

import { samePageSize } from '../../../continuous-section-sheet.ts';
import type { PageGeometry } from '../../../page-geometry.ts';
import { resolveSectionColumns } from '../../../section-columns.ts';
import type { SectionProperties } from '../../../section-properties.ts';
import type { SectionFlow } from '../../page-filler.ts';

export interface SectionOfStory {
  readonly properties: SectionProperties;
  readonly geometry: PageGeometry;
}

/**
 * `before` and `after` are the sections around it. A section starts on the sheet of the one
 * before it with `w:type` continuous (CT_SectType, ECMA-376 Part 1, 17.6.22), when both have the
 * same page size. The break that ends a section is the type of the next one, and its columns
 * balance before a continuous one (17.6.4), unless the document fills them
 * (`w:noColumnBalance`, Part 4, 14.8.3.27).
 */
export function sectionFlow(
  { properties, geometry }: SectionOfStory,
  before: SectionOfStory | undefined,
  after: SectionOfStory | undefined,
  {
    noColumnBalance = false,
    markJoinsBreak = false,
    endnotesFollowTable = false,
  }: {
    readonly noColumnBalance?: boolean;
    /** From `sectionMarksJoiningBreakSheet`. */
    readonly markJoinsBreak?: boolean;
    /** From `endnotesFollowTable`. */
    readonly endnotesFollowTable?: boolean;
  } = {}
): SectionFlow {
  const beforeContinuous = after?.properties.breakType === 'continuous';
  const { left, right } = geometry.margin;
  const { count, lefts, widths, separator } = resolveSectionColumns(
    properties.columns,
    geometry.width - left - right
  );
  return {
    columns: lefts.map((x, column) => ({ x, width: widths[column]! })),
    separator,
    left,
    sharesSheet:
      before !== undefined &&
      properties.breakType === 'continuous' &&
      samePageSize(before.geometry, geometry),
    balances: count > 1 && beforeContinuous && !noColumnBalance,
    markCollapses: beforeContinuous || endnotesFollowTable,
    ...(properties.pageNumbering?.start === undefined
      ? {}
      : { restart: properties.pageNumbering.start }),
    markJoinsBreak: markJoinsBreak && !(count > 1 && beforeContinuous && !noColumnBalance),
  };
}
