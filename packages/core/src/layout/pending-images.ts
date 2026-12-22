import type { ImageResourceState } from '../store/package/image-resources.ts';
import { forEachSemanticDrawing } from './semantic-record-queries.ts';
import type { SemanticLayout } from './semantic-records.ts';

function resourceIsPending(resource: ImageResourceState): boolean {
  switch (resource.kind) {
    case 'pending':
      return true;
    case 'ready':
    case 'unrenderable':
    case 'external':
    case 'missing':
      return false;
    default:
      return resource satisfies never;
  }
}

/** Whether a picture on these pages is still being read. */
export function layoutHasPendingImages(layout: SemanticLayout): boolean {
  let pending = false;
  forEachSemanticDrawing(layout, ({ drawing }) => {
    // A group's own picture can settle at once while a layer picture still loads.
    if (
      resourceIsPending(drawing.resource) ||
      drawing.groupPictureLayers?.some((layer) => resourceIsPending(layer.resource))
    )
      pending = true;
  });
  return pending;
}
