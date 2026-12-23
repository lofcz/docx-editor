// A layout session as it stood before a pass, for a host that drops a paused pass.
//
// A pass replaces the session's fields and does not change what they hold, so a shallow copy
// restores them.

import { snapshotListResolve } from './list-resolve.ts';
import { saveBodyLimit } from './body-block-limit.ts';
import type { LayoutSession } from './layout-session.ts';

// Only a growing prefix moves the boundary between a completed page group
// and later blocks. Ordinary edit snapshots need no copy of that cut.
export function snapshotBodyPrefix(session: LayoutSession): () => void {
  const restore = snapshotLayoutSession(session);
  const restoreLimit = saveBodyLimit(session);
  const restoreLists = snapshotListResolve(session);
  return () => {
    restore();
    restoreLimit?.();
    restoreLists();
  };
}

/** Save `session`; the answer puts it back. */
export function snapshotLayoutSession(session: LayoutSession): () => void {
  const fields = { ...session };
  return () => {
    // The page tree goes on from any state, so the pages that the dropped pass filled stay.
    const { story } = session;
    Object.assign(session, fields);
    session.story = story ?? null;
  };
}
