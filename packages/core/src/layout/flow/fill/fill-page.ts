// Fills one page from its start token. `fill-column.ts` runs the text; the page gives it its
// place and says what the page as a whole has read.
//
// One section with one column so far, without notes and floats.

import type { PageContent, PageFiller } from '../page-filler.ts';
import type { PageFill } from '../page-entry.ts';
import { BlockReader } from './block-reader.ts';
import { columnFiller } from './fill-column.ts';
import type { FlowRules } from './flow-rules.ts';

export const pageFiller: PageFiller<FlowRules> = (rules) => {
  const fillColumn = columnFiller(rules);
  return (start, cursor, environment): PageFill<PageContent> => {
    const { geometry, headerBottom, footerTop, section } = environment;
    const { margin } = geometry;
    const { columns, separator } = cursor.facts.section(section);
    const reader = new BlockReader(cursor);
    const top = 0;
    const height = geometry.height - margin.top - margin.bottom - headerBottom - footerTop;
    const bottom = Math.max(1, height);
    const { end, placed, retreats } = fillColumn(
      start,
      reader,
      { section, column: 0, ...columns[0]!, top, bottom, opensPage: true },
      { notes: null, floats: null }
    );
    return {
      start,
      end,
      environment: environment.key,
      reads: reader.reads,
      height: geometry.height,
      content: {
        placed,
        regions: [{ section, first: 0, top, bottom, columns, separator }],
        notes: [],
        floats: [],
        retreats,
      },
    };
  };
};
