// The break-cache key inputs of one cell paragraph, apart from the exclusion token.
//
// One builder for the placement of a cell and for the lines that it remembers: they may stand
// again only while every part here matches the placement that measured them. Width is left out.

import type { OoxmlElement, OoxmlProperty } from '@docx-editor.dev/core/store';
import { withDrawingContext, type ParagraphKeyInputs } from './layout-cache.ts';
import type { TableFlowDeps } from './semantic-table-layout.ts';

/** Every key input of a cell paragraph except its properties, width and offset. */
export interface CellBreakKeyParts {
  readonly producer: string;
  readonly drawing: string;
  readonly drawingContext: boolean;
  readonly projection: string;
  readonly inTableCell: boolean;
  readonly cellEndMark: boolean;
  readonly rowsClearOutOfCellFloats: boolean;
}

export function cellBreakKeyParts(
  paragraph: OoxmlElement,
  deps: TableFlowDeps,
  inTableCell: boolean,
  cellEndMark: boolean,
  rowsClearOutOfCellFloats: boolean
): CellBreakKeyParts {
  return {
    producer: deps.producer,
    // `||`, not `??`: a per-paragraph callback answering `''` falls through to the
    // document-wide token, as it always has.
    drawing: deps.drawingTokenForParagraph?.(paragraph) || deps.drawingLayoutToken || '',
    drawingContext: deps.inlineDrawingLayout !== undefined,
    projection: deps.projectionTokenForParagraph?.(paragraph) ?? '',
    inTableCell,
    cellEndMark,
    rowsClearOutOfCellFloats,
  };
}

/**
 * Whether `cellBreakKeyParts` would give `known`, without building the parts: every cell of one
 * line asks. Keep it in step with `cellBreakKeyParts`; `cell-break-key-match.test.ts` fails when
 * a part is added to one and not the other.
 */
export function cellBreakKeyPartsMatch(
  paragraph: OoxmlElement,
  deps: TableFlowDeps,
  inTableCell: boolean,
  cellEndMark: boolean,
  rowsClearOutOfCellFloats: boolean,
  known: CellBreakKeyParts
): boolean {
  return (
    known.producer === deps.producer &&
    known.drawing ===
      (deps.drawingTokenForParagraph?.(paragraph) || deps.drawingLayoutToken || '') &&
    known.drawingContext === (deps.inlineDrawingLayout !== undefined) &&
    known.projection === (deps.projectionTokenForParagraph?.(paragraph) ?? '') &&
    known.inTableCell === inTableCell &&
    known.cellEndMark === cellEndMark &&
    known.rowsClearOutOfCellFloats === rowsClearOutOfCellFloats
  );
}

export function cellBreakKeyInputs(
  paragraph: OoxmlElement,
  properties: readonly OoxmlProperty[],
  width: number,
  parts: CellBreakKeyParts,
  offset: number
): ParagraphKeyInputs {
  return {
    paragraph,
    properties,
    width,
    producer: parts.producer,
    // The inline-drawing CONTEXT joins the token exactly as it does in the body flow: the
    // context changes how a paragraph breaks (drawings become measured atoms), so a
    // token-less pass with the context may not share cell entries with one without it.
    drawingToken: withDrawingContext(parts.drawing, parts.drawingContext),
    projectionToken: `${parts.projection}|inTableCell:${parts.inTableCell}|cellEndMark:${parts.cellEndMark}|from:${offset}|rowsClear:${parts.rowsClearOutOfCellFloats}`,
  };
}
