import type { TreeDocxSessionView } from '@docx-editor.dev/core/binding';
import type { SemanticSelection } from '@docx-editor.dev/core/layout';
import type { StoryScope } from '@docx-editor.dev/core/store';
import { createBlockReservationState } from '../layout/block-reservations.ts';
import { createContentControlCollapseState } from '../layout/content-control-collapse-state.ts';
import type { SurfaceBlockReservations } from './surface-block-reservations.ts';
import type {
  ConfigureInitialBlockView,
  SurfaceContentControlCollapse,
} from './surface-content-control-collapse.ts';

import { paragraphMaybeInTableCell } from './caret-table-candidate.ts';
import { changedDisclosure } from './disclosure-viewport.ts';

interface SurfaceBlockViewDeps {
  anchor(id: string | undefined): void;
  /** A block is about to get another height: the line that the reader sees stays in place. */
  holdLine(): void;
  scope(): StoryScope;
  destroyed(): boolean;
  resolveNodeId(id: string): string | undefined;
  invalidate(reason: string): void;
  flush(): void;
}

/** Bind local block views to one canonical session and its existing layout scheduler. */
export function createSurfaceBlockView(
  session: Pick<TreeDocxSessionView, 'currentPackage' | 'paragraphIdsIn'>,
  deps: SurfaceBlockViewDeps,
  configureInitialBlockView?: ConfigureInitialBlockView
) {
  const state = createContentControlCollapseState();
  const part = () => {
    const pkg = session.currentPackage();
    return pkg.parts.get(pkg.mainDocumentPart)!;
  };
  const reservations = createBlockReservationState((id) => paragraphMaybeInTableCell(part(), id));
  if (configureInitialBlockView) {
    const pkg = session.currentPackage();
    const initialPart = pkg.parts.get(pkg.mainDocumentPart)!;
    let active = true;
    const checkActive = () => {
      if (!active) throw new Error('The initial block view is closed.');
    };
    try {
      configureInitialBlockView(pkg, {
        collapsedContentControls() {
          checkActive();
          return state.current();
        },
        setCollapsedContentControls(next) {
          checkActive();
          const result = state.set(initialPart, next);
          return result.ok ? { ok: true } : result;
        },
        setInitialBlockHeights(heights, isCurrent) {
          checkActive();
          reservations.setInitialHeights(heights, (id) => {
            const current = session.currentPackage();
            return current === pkg || isCurrent?.(current, id) === true;
          });
        },
        setBlockInsets(insets) {
          checkActive();
          reservations.setInsets(insets);
        },
      });
    } finally {
      active = false;
    }
  }
  const reveal = (paragraphIds: readonly string[]) => {
    if (!state.reveal(part(), paragraphIds)) return;
    deps.anchor(undefined);
    deps.invalidate('content-control-collapse');
    deps.flush();
  };
  let passFollows = false;
  const roomChanged = () => {
    if (passFollows) return;
    deps.holdLine();
    deps.invalidate('block-reservations');
  };
  const commands: SurfaceContentControlCollapse & SurfaceBlockReservations = {
    collapsedContentControls: state.current,
    setCollapsedContentControls(next) {
      if (deps.destroyed()) return { ok: false, reason: 'document-not-ready' };
      const before = state.current();
      const result = state.set(part(), next);
      if (!result.ok) return result;
      if (result.changed) {
        deps.anchor(changedDisclosure(before, state.current()));
        deps.invalidate('content-control-collapse');
      }
      return { ok: true };
    },
    setBlockReservations(next, groups) {
      if (!deps.destroyed() && reservations.set(next, groups)) roomChanged();
    },
    setBlockInsets(next) {
      if (!deps.destroyed() && reservations.setInsets(next)) roomChanged();
    },
  };
  return {
    commands,
    collapseOption: state.option,
    reservations: reservations.option,
    /** Lets the host set its room for the pass that follows, which reads it anyway. */
    beforePass(askHosts: () => void) {
      passFollows = true;
      try {
        askHosts();
      } finally {
        passFollows = false;
      }
    },
    reconcile: () => state.reconcile(part(), deps.resolveNodeId),
    reveal,
    // Use before edits and after their selection moves: Enter can create a hidden body paragraph.
    revealSelection(next: SemanticSelection) {
      if (!state.current().length) return;
      const { anchor, head } = next;
      if (anchor.paragraphId === head.paragraphId) return reveal([head.paragraphId]);
      const order = session.paragraphIdsIn(deps.scope());
      const a = order.indexOf(anchor.paragraphId),
        b = order.indexOf(head.paragraphId);
      if (a >= 0 && b >= 0) reveal(order.slice(Math.min(a, b), Math.max(a, b) + 1));
    },
  };
}
