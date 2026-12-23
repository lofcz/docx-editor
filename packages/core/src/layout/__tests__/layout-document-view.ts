import { layoutDocumentViewSteps, type LayoutDocumentViewOptions } from '../document-layout-coordinator.ts';
import { drainLayoutSteps, withFieldScope } from '../layout-steps.ts';
import type { SemanticLayout } from '../semantic-records.ts';

/** The whole view in one run, as a host has it once the last step is done. */
export function layoutDocumentView(options: LayoutDocumentViewOptions): SemanticLayout {
  return withFieldScope(options, () => drainLayoutSteps(layoutDocumentViewSteps(options)));
}
