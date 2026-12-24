// The part of a paste that belongs to the host (`PaginatedSurface.pasteRich`).
//
// It runs in the transaction that lands the fragment. When it throws, that fragment is refused
// and the paste goes on with the next flavour, so the user's text lands. The error is the host's
// all the same: it is thrown once the paste is done, as a commit does with a host callback.

import type { FragmentPasteResult, PasteStage } from '../store/store/tree-package-fragment.ts';
import { errorOf, type ThrownError } from './surface-commit-state.ts';

export interface StagedPaste {
  /** What the store runs, or undefined for a paste without a host's part. */
  readonly stage: PasteStage | undefined;
  /** Land a fragment. A throw of the host's part refuses it, and any other throw passes. */
  land(run: () => FragmentPasteResult): FragmentPasteResult;
  /** Throw what the host's part threw. Call it when the paste is done. */
  finish(): void;
}

export function stagedPaste(stage: PasteStage | undefined): StagedPaste {
  let thrown: ThrownError | undefined;
  let refused = false;
  return {
    stage:
      stage &&
      ((ctx) => {
        const error = errorOf(() => stage(ctx));
        if (!error) return;
        thrown ??= error;
        refused = true;
        throw error.value;
      }),
    land(run) {
      refused = false;
      try {
        return run();
      } catch (error) {
        if (!refused) throw error;
        return { ok: false, reason: 'invalidArgs', detail: 'fragment-stage' };
      }
    },
    finish() {
      if (thrown) throw thrown.value;
    },
  };
}
