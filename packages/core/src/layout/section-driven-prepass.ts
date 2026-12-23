// What the old driver reads of a whole section before it places the first block: keys that name
// each block with its neighbours, the floating tables with their anchors, and the space between
// the paragraphs. All of it is made for every block, so a pass that the page flow lays out does
// not ask for it. It goes with the driver.

import { paragraphOrderMemo } from './section-preparation.ts';
import type { createLeadingBreakGroups } from './leading-break-border-group.ts';
import type { LayoutSteps } from './layout-steps.ts';
import { resolveListAutoSpacing } from './list-auto-spacing.ts';
import type { RevisionDisplayMode } from './revision-projection.ts';
import type { SectionBlocks } from './section-blocks.ts';
import { sectionFlowKeys, type SectionFlowKeyInputs } from './section-flow-keys.ts';
import { autofitPrepassInputsMatch, sectionPrepassInputsMatch } from './section-prepass-inputs.ts';
import type { SectionPrepass } from './section-prepass-types.ts';
import type { BlockLayoutOptions } from './semantic-layout-options.ts';
import { anchorFlow } from './table-float-exclusion.ts';
import { terminalTextTableGroup } from './terminal-table-anchor.ts';
import type { TocIdSets } from './toc-id-sets.ts';

export interface DrivenSection {
  readonly prepass: SectionPrepass;
  /** The last pass of the driver had the same inputs; the blocks may differ. */
  readonly inputsEqual: boolean;
  /** The same, but for the list items. */
  readonly nonListInputsEqual: boolean;
  /** The same, but for the list items and the numbering. */
  readonly rowInputsEqual: boolean;
}

export function* drivenSection(
  blocks: SectionBlocks,
  previous: SectionPrepass | undefined,
  {
    options,
    displayMode,
    tocIds,
    unframed,
    leadingBreakGroups,
    keptTables,
  }: {
    readonly options: BlockLayoutOptions;
    readonly displayMode: RevisionDisplayMode;
    readonly tocIds: TocIdSets;
    /** One column, and no frame was refused: the blocks keep the spacing found here. */
    readonly unframed: boolean;
    readonly leadingBreakGroups: Pick<ReturnType<typeof createLeadingBreakGroups>, 'flowKeys'>;
    readonly keptTables: SectionFlowKeyInputs['keptTables'];
  }
): LayoutSteps<DrivenSection> {
  const { bodies, listItems, contentWidth, styleCascade, tocToken } = blocks;
  const nonListInputsEqual = sectionPrepassInputsMatch(previous, blocks);
  const rowInputsEqual = autofitPrepassInputsMatch(previous, blocks, nonListInputsEqual);
  const inputsEqual = nonListInputsEqual && previous.listItems === listItems;
  if (blocks.driven)
    return { prepass: blocks.driven, inputsEqual, nonListInputsEqual, rowInputsEqual };

  const { revisionAuthorFilter: authorFilter, compatibilityMode } = options;
  const prepared = resolveListAutoSpacing(
    blocks.prepared,
    options.paragraphLineUnitPt,
    styleCascade,
    unframed
  );
  if (prepared.length >= 512) yield;
  const keys = prepared.map((entry) => entry.key);
  const positioned = anchorFlow(
    prepared,
    contentWidth,
    styleCascade,
    displayMode,
    authorFilter,
    compatibilityMode
  );
  const terminalTextTables = terminalTextTableGroup(
    prepared,
    contentWidth,
    styleCascade,
    displayMode,
    authorFilter,
    compatibilityMode
  );
  // The flow keys and what they read: keep flags, marker texts, and the interned keys.
  if (prepared.length >= 512) yield;
  const flowFolds = sectionFlowKeys({
    prepared,
    keys,
    positioned,
    terminalTextTables,
    styleCascade,
    listItems,
    tocToken,
    tocIds,
    leadingBreakFlowKeys: leadingBreakGroups.flowKeys,
    keptTables,
    flowKeyIntern: previous?.flowKeyIntern,
  });
  const { driven: _driven, savedMarks: _marks, change: _change, ...inputs } = blocks;
  const orderSource = (inputsEqual && unframed) || rowInputsEqual ? previous : null;
  const prepass: SectionPrepass = {
    ...inputs,
    positioned,
    drawingEpoch: blocks.drawingEpoch ?? '',
    baseProjectionEpoch: blocks.baseProjectionEpoch ?? '',
    projectionEpoch: blocks.projectionEpoch ?? '',
    prepared,
    keys,
    paragraphDocumentOrder: paragraphOrderMemo(orderSource, bodies),
    ...flowFolds,
    terminalTextTables,
  };
  blocks.driven = prepass;
  if (bodies.length >= 512) yield;
  return { prepass, inputsEqual, nonListInputsEqual, rowInputsEqual };
}
