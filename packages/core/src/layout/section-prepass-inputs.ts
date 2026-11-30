import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { blockReservationToken } from './block-reservations.ts';
import type { ResolvedListItem } from './list-resolve.ts';
import type { SectionPrepass } from './section-prepass-types.ts';

export type SectionPrepassInputs = Pick<
  SectionPrepass,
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
