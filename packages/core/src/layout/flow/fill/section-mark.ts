// The empty paragraph that carries the mark of its section (`w:sectPr`, CT_SectPr, ECMA-376
// Part 1, 17.6.18): when it takes no room, and where it stays.

import type { OoxmlElement } from '../../../store/package/ooxml-tree.ts';
import { LINE_FLAGS, type BlockRules } from '../../boxes/block-box.ts';
import { markKeepsSpaceBefore, markStaysAfterTable } from '../../section-mark-break.ts';
import type { FlowBlock, SectionFlow } from '../page-filler.ts';
import { paragraphOf } from './block-reader.ts';
import { tableContentOf } from '../../boxes/table-boxes.ts';
import type { FlowRules } from './flow-rules.ts';

const nodeOf = (block: FlowBlock): OoxmlElement => block.box.input.content as OoxmlElement;

const isTable = (block: FlowBlock | undefined): block is FlowBlock =>
  block?.box.profile.kind === 'table';

/** `w:tblpPr` of a table that is placed beside the text. */
const floatOf = ({ box: { profile } }: FlowBlock) =>
  profile.kind === 'table' ? tableContentOf(profile).structure?.float : undefined;

/** What an empty mark that ends a section shows, or null for every other block. */
export function sectionMarkOf(block: FlowBlock | undefined): BlockRules['emptyMark'] {
  const rules = paragraphOf(block)?.rules;
  return block?.closesSection && rules?.closesSection ? rules.emptyMark : null;
}

/**
 * `w:pageBreakBefore` (17.3.1.23) of a block. The empty mark after the content of a section
 * ignores it: the break type of the next section decides where that one starts.
 */
export function breaksBefore(block: FlowBlock): boolean {
  const { rules } = block.box.profile;
  if (!rules.breakBefore) return false;
  const isEmpty = rules.closesSection === 'mark' || rules.closesSection === 'inert';
  return !isEmpty || block.opensSection || !block.closesSection;
}

/** An empty mark that closes a table before a continuous section. It keeps its line. */
function closesTable(
  block: FlowBlock,
  above: FlowBlock | undefined,
  flow: SectionFlow,
  { compatibilityMode }: FlowRules
): above is FlowBlock {
  return (
    flow.markCollapses === true &&
    isTable(above) &&
    markStaysAfterTable(nodeOf(block), floatOf(above), compatibilityMode)
  );
}

/**
 * Whether the block is an empty section mark that takes no room, before a continuous section. A
 * mark that is all its section holds keeps its line, and so does one that anchors text frames.
 */
export function collapses(
  block: FlowBlock | undefined,
  above: FlowBlock | undefined,
  flow: SectionFlow,
  rules: FlowRules
): boolean {
  if (!block || !flow.markCollapses || block.opensSection || !sectionMarkOf(block)) return false;
  const frame = paragraphOf(above)?.rules.frame;
  if (frame && !frame.isDropCap) return false;
  return !breaksBefore(block) && !closesTable(block, above, flow, rules);
}

/**
 * Whether the block is the empty mark of a section that stays on the sheet which a page break right
 * above it ends. It shows nothing there.
 */
export function staysBelowBreak(
  block: FlowBlock,
  above: FlowBlock | undefined,
  { markJoinsBreak }: SectionFlow
): boolean {
  if (!markJoinsBreak || above?.section !== block.section || !sectionMarkOf(block)) return false;
  const flags = paragraphOf(above)?.lines.flags;
  return !!flags && (flags[flags.length - 1]! & LINE_FLAGS.pageBreakAfter) !== 0;
}

/** Whether the mark stands right below the table it closes, without its space before. */
export const dropsSpaceBelowTable = (
  block: FlowBlock,
  above: FlowBlock | undefined,
  flow: SectionFlow,
  rules: FlowRules
): boolean =>
  sectionMarkOf(block) !== null &&
  closesTable(block, above, flow, rules) &&
  // Only a table in the text closes with an edge above the mark.
  (!!floatOf(above) || !markKeepsSpaceBefore(nodeOf(block), nodeOf(above)));
