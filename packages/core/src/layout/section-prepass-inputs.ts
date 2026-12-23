import type { BlockReservations } from './block-reservations.ts';
import type { NumberingIndex } from './numbering-index.ts';
import type { StyleCascadeTable } from './style-cascade.ts';

/** What all blocks of a section are prepared with. An epoch that is null matches no other. */
export interface SectionPrepassInputs {
  /** Ownership of the prepared break keys. */
  readonly keyScope?: object;
  /** Frame admission depends on column policy and probe-disabled paragraph IDs. */
  readonly framePolicy: string;
  readonly producer: string;
  readonly contentWidth: number;
  readonly styleCascade: StyleCascadeTable | undefined;
  /**
   * The numbering index `hostedTextboxListToken` reads. Compared by IDENTITY: a story with
   * no numbered paragraphs of its own can host a text box whose list a numbering edit
   * renumbers, and then the list items are the same (empty) map while every hosted token in
   * `entry.key` is stale.
   */
  readonly numberingIndex: NumberingIndex | undefined;
  readonly blockReservations: BlockReservations | undefined;
  readonly tocToken: string;
  /**
   * The story-wide REF values token. Compared WHOLE, like {@link tocToken} and for the same
   * shape of reason: a renumbering edit in one section moves a REF value painted in another
   * whose blocks and list map are identity-unchanged, so no per-section input sees it.
   */
  readonly refToken: string;
  readonly drawingEpoch: string | null;
  readonly baseProjectionEpoch: string | null;
  readonly projectionEpoch: string | null;
}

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
