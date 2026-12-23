import { withDrawingContext } from './layout-cache.ts';
import type { BlockLayoutOptions } from './semantic-layout-options.ts';
import {
  baseBodyProjectionEpoch,
  bodyFlowProjectionEpoch,
} from './content-control-collapse-flow.ts';

export function prepassEpochs(
  options: BlockLayoutOptions,
  columns: number,
  hasInlineDrawingContext: boolean
) {
  // Reuse the prepass when all blocks and resource epochs match. Per-paragraph drawing
  // tokens without an epoch force a fresh pass. Inline drawings also depend on context.
  const drawingEpoch =
    (options.drawingTokenForParagraph !== undefined || options.drawingLayoutToken !== undefined) &&
    options.drawingLayoutEpoch === undefined
      ? null
      : withDrawingContext(options.drawingLayoutEpoch ?? '', hasInlineDrawingContext);
  // Folds and reservations move placement. They keep each paragraph's measurements.
  const baseProjectionEpoch = baseBodyProjectionEpoch(options);
  const projectionEpoch = bodyFlowProjectionEpoch(options);
  // A bare section mark's shading depends on the next section's break (`marksPageBreak`).
  const policy =
    (columns === 1 ? 'body' : 'columns') +
    `|${options.paragraphLineUnitPt ?? '-'}|${options.sectionMarkCollapses === true ? 'c' : 'p'}`;

  return { framePolicy: policy, drawingEpoch, baseProjectionEpoch, projectionEpoch };
}
