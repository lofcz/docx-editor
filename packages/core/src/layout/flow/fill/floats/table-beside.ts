// A table on a page with floats: its rows make room for them, and its cells anchor some.
//
// The rows of such a table depend on where it stands. So nothing that the table keeps for other
// pages is used here, and nothing is kept (`boxes/table-memory.ts`).

import { emptyMemory } from '../../../boxes/table-memory.ts';
import { TableRowBoxes } from '../../../boxes/table-row-boxes.ts';
import type { TableContent } from '../../../boxes/table-boxes.ts';
import type { ExclusionZone } from '../../../drawing-exclusion.ts';
import type { TableFlowDeps } from '../../../table-flow-deps.ts';

/** What the page gives a table that stands beside its floats. */
export interface TableBeside {
  readonly deps: Pick<
    TableFlowDeps,
    | 'anchorFrameBase'
    | 'pageContentClip'
    | 'publishAnchoredDrawings'
    | 'collectAnchoredDrawings'
    | 'columnBoxForParagraph'
    | 'onAnchorShift'
    | 'onAnchorRepublish'
    | 'pageExclusionZones'
    | 'paragraphOrderIndex'
    | 'tableProbeFrame'
  >;
  /** The number of the column, in a section with more than one: other columns keep their floats. */
  readonly column: number | undefined;
  /** The rows are placed from the start: the page forgets the drawings of a try before. */
  begin(): void;
}

/** Every row is laid out at its place. */
class PlacedRowsOnly extends TableRowBoxes {
  override heightOf(): null {
    return null;
  }
  override startsIn(...[, , , , , probe]: Parameters<TableRowBoxes['startsIn']>): boolean {
    return probe();
  }
  override place(): null {
    return null;
  }
}

/** The rows of a table for the page that gives `beside`. */
export function contentBeside(content: TableContent, { deps, begin }: TableBeside): TableContent {
  let earlier: readonly ExclusionZone[] | null = null;
  return {
    ...content,
    deps: {
      ...content.deps,
      ...deps,
      pageExclusionZones: () => earlier ?? deps.pageExclusionZones?.() ?? [],
    },
    memory: { ...emptyMemory(), rowBoxes: new PlacedRowsOnly() },
    begin(part) {
      begin();
      content.begin(part);
    },
    among(zones) {
      earlier = zones;
    },
  };
}
