import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { blockReservationToken } from './block-reservations.ts';
import type { LayoutSession } from './layout-session.ts';
import type { ResolvedListItem } from './list-resolve.ts';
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
export function sectionPrepassInputsMatch(
  previous: SectionPrepass | null | undefined,
  next: SectionPrepassInputs
): previous is SectionPrepass {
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

/** Pick the strongest partial prepass reuse source when only lists, folds, or reservations moved. */
export function resolvePrepassReuse(
  previous: SectionPrepass | null | undefined,
  inputs: SectionPrepassInputs,
  listItems: ReadonlyMap<string, ResolvedListItem> | undefined,
  nonListValid: boolean,
  inputsValid: boolean,
  unframed: boolean
): { source: SectionPrepass | null; stillValid?: (block: OoxmlElement) => boolean } {
  if (!unframed || !previous) return { source: null };
  if (inputsValid) return { source: previous };
  if (nonListValid) {
    return {
      source: previous,
      stillValid: (block) =>
        block.kind === 'paragraph' &&
        previous.listItems?.get(block.id) === listItems?.get(block.id),
    };
  }
  if (
    previous.listItems === listItems &&
    sectionPrepassInputsMatch(previous, {
      ...inputs,
      blockReservations: previous.blockReservations,
      projectionEpoch: previous.projectionEpoch,
    })
  ) {
    return {
      source: previous,
      stillValid: (block) =>
        blockReservationToken(previous.blockReservations, block.id) ===
        blockReservationToken(inputs.blockReservations, block.id),
    };
  }
  return { source: null };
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
  const previous = (session?.prepass as SectionPrepass | null | undefined)?.bodies;
  if (!previous || previous.length !== end - start) return blocks.slice(start, end);
  for (let i = 0; i < previous.length; i++) {
    if (previous[i] !== blocks[start + i]) return blocks.slice(start, end);
  }
  return previous;
}
