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
