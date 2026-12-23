import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';

/** `read`, asked again only after a commit that changed more than characters. */
export function keptByStructure<T>(
  session: Pick<TreeDocxSessionView, 'structureRevision'>,
  read: () => T
): () => T {
  let kept: { readonly structure: number; readonly value: T } | null = null;
  return () => {
    const structure = session.structureRevision();
    if (kept?.structure !== structure) kept = { structure, value: read() };
    return kept.value;
  };
}
