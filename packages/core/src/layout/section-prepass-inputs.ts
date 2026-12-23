import type { OoxmlElement } from '@docx-editor.dev/core/store';
import type { LayoutSession } from './layout-session.ts';
import type { SectionBlocks } from './section-blocks.ts';
import type { SectionPrepass } from './section-prepass-types.ts';

export type SectionPrepassInputs = Pick<
  SectionPrepass,
  | 'keyScope'
  | 'framePolicy'
  | 'producer'
  | 'contentWidth'
  | 'styleCascade'
  | 'numberingIndex'
  | 'blockReservations'
  | 'tocToken'
  | 'refToken'
> & {
  drawingEpoch: string | null;
  baseProjectionEpoch: string | null;
  projectionEpoch: string | null;
};

/** List maps compare separately; each prepared table key includes its own list tokens. */
export function sectionPrepassInputsMatch<Previous extends SectionPrepassInputs>(
  previous: Previous | null | undefined,
  next: SectionPrepassInputs
): previous is Previous {
  return (
    previous != null &&
    next.drawingEpoch !== null &&
    next.baseProjectionEpoch !== null &&
    next.projectionEpoch !== null &&
    previous.keyScope === next.keyScope &&
    previous.framePolicy === next.framePolicy &&
    previous.drawingEpoch === next.drawingEpoch &&
    previous.baseProjectionEpoch === next.baseProjectionEpoch &&
    previous.blockReservations === next.blockReservations &&
    previous.projectionEpoch === next.projectionEpoch &&
    previous.producer === next.producer &&
    previous.contentWidth === next.contentWidth &&
    previous.styleCascade === next.styleCascade &&
    previous.numberingIndex === next.numberingIndex &&
    previous.tocToken === next.tocToken &&
    previous.refToken === next.refToken
  );
}

/** Numbering reaches tables through cell list tokens; other prepass inputs stay valid. */
export function autofitPrepassInputsMatch(
  previous: SectionPrepass | null | undefined,
  inputs: SectionPrepassInputs,
  nonListValid: boolean
): boolean {
  return (
    nonListValid ||
    sectionPrepassInputsMatch(previous, { ...inputs, numberingIndex: previous?.numberingIndex })
  );
}

/**
 * A w:sectPr (CT_SectPr, ECMA-376 Part 1 §§17.6.17 and 17.6.18) delimits a section.
 * Keep the exact immutable block list when edits before it shift both bounds.
 * Frame and floating-table checks (w:framePr, CT_FramePr, §17.3.1.11 and
 * w:tblpPr, CT_TblPPr, §17.4.57) can then reuse their list results. The section
 * still validates its geometry, styles, numbering, and other flow inputs.
 */
export function sectionBlockSlice(
  session: LayoutSession | undefined,
  blocks: readonly OoxmlElement[],
  start: number,
  end: number
): readonly OoxmlElement[] {
  const previous = (session?.prepass as SectionBlocks | null | undefined)?.bodies;
  if (!previous || previous.length !== end - start) return blocks.slice(start, end);
  for (let i = 0; i < previous.length; i++) {
    if (previous[i] !== blocks[start + i]) return blocks.slice(start, end);
  }
  return previous;
}
