// What a block shows that is not in its content: the pictures it names, the values of its
// references, and what the host puts into its text. Another value makes the block again, and no
// other block.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { blockReservationToken } from '../block-reservations.ts';
import type { RefFieldContext } from '../field-ref.ts';
import { refTokenForTableBlock } from '../field-ref.ts';
import { drawingTokenForTableBlockMemo } from '../inline-drawing-source.ts';
import { aggregateParagraphTokensForTableBlock, framedTokenJoin } from '../layout-cache.ts';
import type { BlockLayoutOptions } from '../semantic-layout-options.ts';
import { tableParagraphsInOrder } from '../table-paragraph-tokens.ts';
import { styleSeparatorToken } from '../style-separator-group.ts';

type DrawingTokens = Pick<
  BlockLayoutOptions,
  'drawingTokenForParagraph' | 'drawingLayoutToken' | 'drawingLayoutEpoch'
>;

/** The state of the drawings in a block, or of all of them when the host cannot tell them apart. */
export function drawingTokenOf(
  block: OoxmlElement,
  { drawingTokenForParagraph, drawingLayoutToken, drawingLayoutEpoch }: DrawingTokens
): string {
  // `||`, not `??`: a provider that answers `''` falls through to the token of the document.
  const own =
    block.kind === 'paragraph'
      ? styleSeparatorToken(block, drawingTokenForParagraph)
      : block.kind === 'table' && drawingTokenForParagraph
        ? drawingTokenForTableBlockMemo(block, drawingLayoutEpoch, drawingTokenForParagraph)
        : '';
  return own || drawingLayoutToken || '';
}

/** The values that the reference fields of a block show (`REF`, ECMA-376 Part 1, 17.16.5.51). */
export function refTokenOf(block: OoxmlElement, refFields: RefFieldContext | undefined): string {
  if (!refFields) return '';
  return block.kind === 'table'
    ? refTokenForTableBlock(block, refFields)
    : styleSeparatorToken(block, ({ id }) => refFields.tokenForParagraph(id));
}

type ProjectionTokens = Pick<
  BlockLayoutOptions,
  'projectionTokenForParagraph' | 'projectionTokenForTable'
>;

/** The links, document properties and host widgets that the text of a block shows. */
export function projectionTokenOf(
  block: OoxmlElement,
  { projectionTokenForParagraph, projectionTokenForTable }: ProjectionTokens
): string {
  if (block.kind === 'paragraph') return styleSeparatorToken(block, projectionTokenForParagraph);
  if (block.kind !== 'table' || !projectionTokenForParagraph) return '';
  return (
    projectionTokenForTable?.(block) ??
    aggregateParagraphTokensForTableBlock(block, projectionTokenForParagraph)
  );
}

type Reservations = Pick<BlockLayoutOptions, 'blockReservations'>;

/** All of them for one row of a table, to tell which rows of it another value changes. */
export function rowTokens(
  row: OoxmlElement,
  options: DrawingTokens & ProjectionTokens & Reservations,
  refFields: RefFieldContext | undefined
): string {
  const tokens = [options.drawingLayoutToken ?? ''];
  for (const paragraph of tableParagraphsInOrder(row))
    tokens.push(
      options.drawingTokenForParagraph?.(paragraph) ?? '',
      options.projectionTokenForParagraph?.(paragraph) ?? '',
      (paragraph.kind === 'paragraph' &&
        blockReservationToken(options.blockReservations, paragraph.id)) ||
        '',
      (paragraph.kind === 'paragraph' && refFields?.tokenForParagraph(paragraph.id)) || ''
    );
  return tokens.some((token) => token !== '') ? framedTokenJoin(tokens) : '';
}

/** All of them, for the environment of the block's box. Empty for a block of text alone. */
export function blockTokens(
  block: OoxmlElement,
  options: DrawingTokens & ProjectionTokens,
  refFields: RefFieldContext | undefined
): string {
  const tokens = [
    drawingTokenOf(block, options),
    projectionTokenOf(block, options),
    refTokenOf(block, refFields),
  ];
  return tokens.some((token) => token !== '') ? `\0${framedTokenJoin(tokens)}` : '';
}
