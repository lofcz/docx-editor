import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { UndoTarget } from '../story-index/document-changes.ts';
import type { HistoryPointer } from './story-retention.ts';

/** What the next undo of a package store restores, with an open composition counted. */
export function packageUndoTarget(
  composition: {
    readonly partName: string;
    readonly beforePackage: OoxmlPackage;
    readonly packageWideEffects: boolean;
  } | null,
  pointer: HistoryPointer | undefined,
  storeOf: (partName: string) => { undoTarget(): OoxmlPackage | null } | undefined
): UndoTarget | null {
  if (composition?.packageWideEffects) return { pkg: composition.beforePackage };
  const part = composition?.partName ?? (pointer?.kind === 'story' ? pointer.partName : undefined);
  if (part === undefined) return pointer?.kind === 'package' ? { pkg: pointer.before } : null;
  const pkg = storeOf(part)?.undoTarget();
  return pkg ? { pkg, part } : null;
}
