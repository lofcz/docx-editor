// What the tables of a section are placed with, wherever they stand.

import { bodyLineId } from '../body-line-id.ts';
import { tableTopLeads } from '../cell-edge-neighbours.ts';
import type { SectionBlocks } from '../section-blocks.ts';
import { createTableBorderOwnershipBudget } from '../table-borders.ts';
import { documentOpeningCellParagraph } from '../table-cell-terminator.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { createTableVMergeResolveBudget } from '../table-vmerge.ts';
import type { ParagraphLinesContext } from './paragraph-lines.ts';

/**
 * The inputs of a table without a place in the flow: no position, no floats, and no sink for
 * drawings.
 */
export function tableInputsOf(
  { options, measurer, producer, styleCascade, displayMode, ...context }: ParagraphLinesContext,
  cache: TableFlowDeps['cache'],
  { prepared }: Pick<SectionBlocks, 'prepared'>,
  /** The prepared blocks of the last pass over the section. */
  last?: SectionBlocks['prepared']
): TableFlowDeps {
  const { authorFilter, refFields, bodyPageFields, hostedStory } = context;
  const first = prepared[0];
  return {
    paragraphLineUnitPt: options.paragraphLineUnitPt,
    measurer,
    cache,
    producer,
    nextLineId: bodyLineId,
    styleCascade,
    // The document's first paragraph keeps its end mark (`cellHidesEndMark`).
    documentFirstParagraphId:
      options.opensDocument && first?.kind === 'table'
        ? documentOpeningCellParagraph(first.table)
        : undefined,
    tableTopLeads: tableTopLeads(prepared, styleCascade, last),
    listItems: options.listItems,
    ...(options.defaultTabStopPt !== undefined
      ? { defaultTabStopPt: options.defaultTabStopPt }
      : {}),
    compatibilityMode: options.compatibilityMode,
    ...(options.blockReservations ? { blockReservations: options.blockReservations } : {}),
    ...(options.projectLink ? { projectLink: options.projectLink } : {}),
    ...(options.projectFieldLink ? { projectFieldLink: options.projectFieldLink } : {}),
    showFieldCodes: options.showFieldCodes,
    fieldCodeRanges: options.fieldCodeRanges,
    tocLinkStyleRanges: options.tocLinkStyleRanges,
    ...(options.documentProperties ? { documentProperties: options.documentProperties } : {}),
    // Page fields in table cells paint a placeholder for document finalize to fill.
    bodyPageFields,
    ...(refFields ? { refFields } : {}),
    ...(options.noteMarks ? { noteMarks: options.noteMarks } : {}),
    // `!== undefined`, matching how every key lane derives the context bit, so the cell
    // lane's namespace can never disagree with the body's about whether a context exists.
    ...(options.inlineDrawingLayout !== undefined
      ? { inlineDrawingLayout: options.inlineDrawingLayout, hostedStory }
      : {}),
    ...(options.drawingTokenForParagraph
      ? { drawingTokenForParagraph: options.drawingTokenForParagraph }
      : options.drawingLayoutToken
        ? { drawingLayoutToken: options.drawingLayoutToken }
        : {}),
    ...(options.projectionTokenForParagraph
      ? { projectionTokenForParagraph: options.projectionTokenForParagraph }
      : {}),
    borderOwnershipBudget: createTableBorderOwnershipBudget(),
    vMergeResolveBudget: createTableVMergeResolveBudget(),
    displayMode,
    ...(authorFilter ? { revisionAuthorFilter: authorFilter } : {}),
  };
}
