// The space between two blocks of a flow.
//
// Contextual spacing (`w:contextualSpacing`, ECMA-376 Part 1, 17.3.1.9) and the automatic spaces
// inside a list (`w:beforeAutospacing` and `w:afterAutospacing`, 17.3.1.33) depend on the
// neighbours, and never on the page. So a box records what it says and asks, as facts of its own,
// and whoever walks the blocks puts the facts of three neighbours together here.

import type { OoxmlElement, OoxmlProperty } from '@docx-editor.dev/core/store';
import { neighbourParagraphStyle } from '../contextual-paragraph-spacing.ts';
import { hiddenMarkNeighboursOf } from '../hidden-paragraph-mark.ts';
import { paragraphAutoSpacingSides, paragraphSpacing } from '../paragraph-style.ts';
import { rowEndMarkStyle } from '../row-end-mark-style.ts';
import { resolveParagraphLayoutInputs, type StyleCascadeTable } from '../style-cascade.ts';
import { styleSeparatorMembersOf } from '../style-separator-group.ts';
import type { TableOpening } from '../table-opening.ts';
import type { BlockRules, SpacingFacts } from './block-box.ts';

/** Spacing of one block, apart from its neighbours. */
export type OwnSpacing = Pick<BlockRules, 'spaceBefore' | 'spaceAfter' | 'spacing'>;

interface SpacedParagraph {
  readonly paragraph?: OoxmlElement;
  readonly props: readonly OoxmlProperty[];
  readonly contextualSpacing: boolean;
  readonly styleId: string | null;
  readonly listItem?: { readonly numId: string };
}

/** What a paragraph's own spacing follows from, when no other paragraph has a part in it. */
interface PlainSpacing {
  readonly contextualSpacing: boolean;
  readonly styleId: string | null;
  readonly lineUnitPt: number | undefined;
  readonly fixedAutoSpacing: boolean;
  readonly own: OwnSpacing;
}
/** Body paragraphs with the same formatting share their properties (`paragraph-style-base.ts`). */
const plainSpacings = new WeakMap<readonly OoxmlProperty[], PlainSpacing>();

export function paragraphOwnSpacing(
  block: SpacedParagraph,
  lineUnitPt: number | undefined,
  styles: StyleCascadeTable | undefined
): OwnSpacing {
  const { paragraph, props, contextualSpacing, styleId, listItem } = block;
  if (
    listItem ||
    (paragraph && (styleSeparatorMembersOf(paragraph) || hiddenMarkNeighboursOf(paragraph)))
  )
    return ownSpacingOf(block, lineUnitPt, styles);
  const fixedAutoSpacing = styles?.fixedParagraphSpacing === true;
  const known = plainSpacings.get(props);
  if (
    known?.contextualSpacing === contextualSpacing &&
    known.styleId === styleId &&
    known.lineUnitPt === lineUnitPt &&
    known.fixedAutoSpacing === fixedAutoSpacing
  )
    return known.own;
  const own = ownSpacingOf(block, lineUnitPt, styles);
  plainSpacings.set(props, { contextualSpacing, styleId, lineUnitPt, fixedAutoSpacing, own });
  return own;
}

function ownSpacingOf(
  { paragraph, props, contextualSpacing, styleId, listItem }: SpacedParagraph,
  lineUnitPt: number | undefined,
  styles: StyleCascadeTable | undefined
): OwnSpacing {
  const fixedAutoSpacing = styles?.fixedParagraphSpacing === true;
  const context = { fixedAutoSpacing, ...(lineUnitPt === undefined ? {} : { lineUnitPt }) };
  const said = props.filter(({ localName }) => localName === 'spacing');
  const own = paragraphSpacing(said, context);
  const inList = listItem ? paragraphSpacing(said, { ...context, inList: true }) : own;
  // Paragraphs that a style separator joins stand as one block. It ends as the last one does.
  const members = paragraph && styleSeparatorMembersOf(paragraph);
  const [first, last] = [members?.[0]?.paragraph, members?.at(-1)?.paragraph];
  const lastAfter = last && afterOf(last, context, styles);
  const removed = paragraph && hiddenMarkNeighboursOf(paragraph);
  return {
    spaceBefore: own.before,
    spaceAfter: lastAfter ?? own.after,
    spacing: {
      contextual: contextualSpacing,
      style: styleId,
      opensWith: first ? neighbourParagraphStyle(first, styles) : styleId,
      closesWith: last ? neighbourParagraphStyle(last, styles) : styleId,
      ...(removed?.before ? { removedAbove: styleOf(removed.before, styles) } : {}),
      ...(removed?.after ? { removedBelow: styleOf(removed.after, styles) } : {}),
      list: listItem?.numId ?? null,
      endsInList: listItem !== undefined && members === undefined,
      inList: { before: inList.before, after: lastAfter ?? inList.after },
      automaticBefore: paragraphAutoSpacingSides(said, { fixedAutoSpacing }).before,
      floats: false,
    },
  };
}

const styleOf = (paragraph: OoxmlElement, styles: StyleCascadeTable | undefined): string | null =>
  neighbourParagraphStyle(paragraph, styles) ?? null;

function afterOf(
  paragraph: OoxmlElement,
  context: { readonly fixedAutoSpacing: boolean; readonly lineUnitPt?: number },
  styles: StyleCascadeTable | undefined
): number {
  // The width decides no space. Any one gives the properties of the cascade.
  const { props } = resolveParagraphLayoutInputs(
    paragraph,
    1000,
    styles,
    undefined,
    undefined,
    false,
    context.lineUnitPt ?? 12
  );
  return paragraphSpacing(props, context).after;
}

export function tableSpacingFacts(
  opening: TableOpening | undefined,
  floats: boolean,
  styles: StyleCascadeTable | undefined
): SpacingFacts {
  // A table with no row in the view has no edge, and nothing matches.
  const hasEdge = opening?.rowId !== undefined;
  return {
    contextual: false,
    style: null,
    opensWith: hasEdge ? neighbourParagraphStyle(opening.paragraph, styles) : undefined,
    closesWith: hasEdge ? rowEndMarkStyle(styles) : undefined,
    list: null,
    endsInList: false,
    inList: { before: 0, after: 0 },
    automaticBefore: false,
    floats,
  };
}

export interface SpacingSettings {
  /** The space after a block and the space before the next one add up, instead of joining. */
  readonly spacesAddUp: boolean;
  /** The block is the first one of the document. */
  readonly opensDocument: boolean;
}

const matches = (neighbour: string | null | undefined, { spacing }: OwnSpacing): boolean =>
  spacing.contextual && neighbour !== undefined && neighbour === spacing.style;

/** The style beside a block: of a paragraph that left the flow there, or of the block there. */
const styleAbove = ({ spacing }: OwnSpacing, above: OwnSpacing | undefined) =>
  spacing.removedAbove !== undefined ? spacing.removedAbove : above?.spacing.closesWith;
const styleBelow = ({ spacing }: OwnSpacing, below: OwnSpacing | undefined) =>
  spacing.removedBelow !== undefined ? spacing.removedBelow : below?.spacing.opensWith;

/**
 * The space before and after `block` between its neighbours in the flow. A section starts and
 * ends with no neighbour. What a page top or bottom drops of the space is not decided here.
 */
export function spaceBeside(
  above: OwnSpacing | undefined,
  block: OwnSpacing,
  below: OwnSpacing | undefined,
  { spacesAddUp, opensDocument }: SpacingSettings
): { readonly before: number; readonly after: number } {
  const { list, inList, automaticBefore } = block.spacing;
  const [sameAbove, sameBelow] = [
    matches(styleAbove(block, above), block),
    matches(styleBelow(block, below), block),
  ];
  let before = block.spaceBefore;
  let after = block.spaceAfter;
  if (sameAbove) before = 0;
  else if (list !== null && (!above || (above.spacing.endsInList && above.spacing.list === list)))
    before = inList.before;
  if (sameBelow) after = 0;
  else if (list !== null && below?.spacing.list === list) after = inList.after;
  if (automaticBefore && (above ? above.spacing.floats : opensDocument)) before = 0;
  // Contextual spacing of the block above drops its space after. The space before this block
  // would join with it to the larger one, so only the rest of it stays.
  if (above && !spacesAddUp && matches(styleBelow(above, block), above))
    before = Math.max(0, before - above.spaceAfter);
  return { before, after };
}
