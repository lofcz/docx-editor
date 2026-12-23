// Loads the pictures that pasted web content names by address.
//
// The engine never fetches. The host gives `resolvePicture`, and the surface asks it for the
// addresses that a paste of this session brought. A placeholder in a file that somebody opens is
// never loaded: that would tell its address that the file was opened. The text is there from the
// first frame, and each picture takes its place when it arrives
// (`store/tree-package-pending-pictures.ts`).

import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';
import { validateEmbeddedImageForCommit } from '../store/package/drawing-package-edit.ts';
import {
  sniffImageMime,
  type ImageDecodePort,
  type SupportedImageMime,
} from '../store/package/image-resources.ts';
import { ORIGIN_IDS } from '../store/registry/frozen-ids.ts';
import { createHostAbortController } from '../store/runtime/host-abort-controller.ts';
import type { TreeModelChange } from '../store/store/tree-store.ts';
import { pendingPictureSources } from '../store/store/tree-package-pending-pictures.ts';

const RASTER_MIMES: readonly string[] = [
  'image/png',
  'image/jpeg',
  'image/gif',
  'image/bmp',
  'image/webp',
] satisfies readonly SupportedImageMime[];

/**
 * Whether a change only completes an earlier edit, as a picture does that arrives after its
 * paste. No text moved, so what the user armed or types meanwhile goes on.
 */
export function completesEarlierEdit(change: TreeModelChange): boolean {
  return (
    change.origin === ORIGIN_IDS.mutationRepair &&
    change.dirty.length === 0 &&
    change.created.length === 0 &&
    change.deleted.length === 0
  );
}

export interface LinkedPictures {
  /** Ask the host for the pictures that a paste brought, each address once. */
  load(sources: readonly string[]): void;
  destroy(): void;
}

export function createLinkedPictures(deps: {
  readonly session: TreeDocxSessionView;
  /** Loads the bytes of the picture at a web address, or null when there is none to have. */
  readonly resolve: (source: string, signal: AbortSignal) => Promise<Uint8Array | null>;
  readonly decodePort: ImageDecodePort;
}): LinkedPictures {
  const { session, resolve, decodePort } = deps;
  const controller = createHostAbortController();
  const { signal } = controller;
  const loading = new Set<string>();
  /** Pictures that came during a composition: the first change after it lets them in. */
  const held = new Map<string, () => boolean>();

  async function loadOne(source: string): Promise<void> {
    const bytes = await resolve(source, signal);
    if (bytes === null || signal.aborted) return;
    const mime = sniffImageMime(bytes);
    if (!RASTER_MIMES.includes(mime)) return;
    const raster = mime as SupportedImageMime;
    const valid = await validateEmbeddedImageForCommit(decodePort, bytes, raster);
    if (!valid.ok || signal.aborted) return;
    const fill = () => session.fillPendingPicture(source, valid.bytes, raster);
    if (!fill() && pendingPictureSources(session.currentPackage()).includes(source)) {
      held.set(source, fill);
    }
  }

  const unsubscribe = session.subscribe(() => {
    if (held.size === 0) return;
    // After the change is published: a write inside a publication has no revision of its own.
    globalThis.queueMicrotask(() => {
      for (const [source, fill] of held) {
        if (signal.aborted) return;
        if (fill()) held.delete(source);
      }
    });
  });

  return {
    load(sources) {
      for (const source of sources) {
        if (loading.has(source)) continue;
        loading.add(source);
        // A picture that does not come stays a placeholder. Another paste of it asks again.
        loadOne(source)
          .catch(() => {})
          .finally(() => loading.delete(source));
      }
    },
    destroy() {
      controller.abort();
      unsubscribe();
    },
  };
}
