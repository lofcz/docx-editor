import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { FragmentMoveLane } from './surface-fragment-move.ts';
import type { TreeApplyResult } from '@docx-editor.dev/core/binding';
import type { SelectionMark } from '@docx-editor.dev/core/store';
import type { StoryScope } from '../store/store/tree-package-store.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';

/** The surface with the internal members that other editor modules reach by cast. */
export type ScaleMutableSurface = PaginatedSurface &
  FragmentMoveLane & {
    /** `preserveStartEdges` keeps a reader who stands at the start edge there: an automatic fit. */
    setScale(nextScale: number, preserveStartEdges?: boolean): boolean;
    /**
     * Record a refusal that a facade gate made before the write reached this surface, so
     * `state().lastRejection` and the host's diagnostics see it as they see a refused write.
     * Returns false.
     */
    publishRefusal(reason: string): false;
    /**
     * Why the mode rules would refuse these automation ops now, or null: the check
     * `applyAutomationOps` makes, without writing. A preview fork asks it so it refuses what a
     * commit would.
     */
    automationWriteRefusal(ops: readonly TreeDocOp[], packageEdits: boolean): string | null;
    /** The ops as `applyAutomationOps` writes them: suggesting mode adds the reader's revision. */
    automationTrackedOps(ops: readonly TreeDocOp[]): readonly TreeDocOp[];
    /**
     * The gated, attributed session write for command lanes that live OUTSIDE this file —
     * today the content-control commands. Same collaboration gate and actor attribution as
     * the typing lane (`applyJournaledOps`); the command's own mode/lock gate has already
     * run. Internal, reached by cast like `setScale` — see `applyGatedSurfaceTreeOps` in
     * `content-controls.ts` for the accessor.
     */
    applyGatedTreeOps(
      ops: readonly TreeDocOp[],
      selectionBefore?: SelectionMark | null,
      selectionAfter?: SelectionMark | null,
      scope?: StoryScope
    ): TreeApplyResult;
  };
