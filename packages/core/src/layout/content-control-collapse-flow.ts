import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { visibleCollapsedControlFlow } from './content-control-collapse-state.ts';
import { noteRoundBlocks } from './note-reserve-search.ts';
import { enumerateDocumentSectionsFromBlocks, type DocumentSection } from './section-properties.ts';
import type { SemanticLayoutOptions } from './semantic-layout-options.ts';

/** The blocks that folded content controls leave, and the sections over them. */
export function visibleBody(
  part: OoxmlPart,
  blocks: readonly OoxmlElement[],
  sections: readonly DocumentSection[],
  options: SemanticLayoutOptions
): readonly [readonly OoxmlElement[], readonly DocumentSection[]] {
  const visible = visibleCollapsedControlFlow(blocks, options.contentControlCollapse);
  // Validation excludes hidden section boundaries, so section properties retain their owners.
  return visible === blocks
    ? [blocks, sections]
    : [visible, enumerateDocumentSectionsFromBlocks(part, visible).sections];
}

/** Filter flow after canonical counters and references resolve, before note pagination rounds. */
export function visibleBodyRound(
  part: OoxmlPart,
  blocks: readonly OoxmlElement[],
  sections: readonly DocumentSection[],
  options: SemanticLayoutOptions
) {
  const [visible, visibleSections] = visibleBody(part, blocks, sections, options);
  return noteRoundBlocks(part, visible, visibleSections, options);
}

/** Base projection epoch before local block reservations or content-control folds. */
export function baseBodyProjectionEpoch(options: SemanticLayoutOptions): string | null {
  return options.projectionTokenForParagraph !== undefined && options.projectionEpoch === undefined
    ? null
    : (options.projectionEpoch ?? '');
}

/** Visibility invalidates placement checkpoints without invalidating paragraph measurements. */
export function bodyFlowProjectionEpoch(options: SemanticLayoutOptions): string | null {
  const base = baseBodyProjectionEpoch(options);
  return base === null
    ? null
    : base +
        (options.blockReservations?.epoch ?? '') +
        (options.contentControlCollapse?.token ?? '');
}
