import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';

/** `read`, asked again only after a commit that changed more than text. */
export function keptByStructure<T>(
  session: Pick<TreeDocxSessionView, 'structureRevision'>,
  read: () => T
): () => T {
  return keptBy(() => session.structureRevision(), read);
}

/** `read`, asked again also after a commit that made or emptied a run. */
export function keptByRuns<T>(
  session: Pick<TreeDocxSessionView, 'runRevision'>,
  read: () => T
): () => T {
  return keptBy(() => session.runRevision(), read);
}

function keptBy<T>(revisionOf: () => number, read: () => T): () => T {
  let kept: { readonly revision: number; readonly value: T } | null = null;
  return () => {
    const revision = revisionOf();
    if (kept?.revision !== revision) kept = { revision, value: read() };
    return kept.value;
  };
}
