// Follows a document from version to version, one record per commit.

import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlPart } from '../package/ooxml-tree.ts';
import { childSplices, commitChildSplices } from '../package/child-edits.ts';
import { relateVersions } from '../package/version-steps.ts';
import { changesOnlyText, characterChanges, type CharacterChange } from './character-changes.ts';

/** What one commit changed. */
export interface DocumentChange {
  readonly fromRevision: number;
  readonly toRevision: number;
  /** The texts that changed, when nothing else did; null for every other commit. */
  readonly characters: readonly CharacterChange[] | null;
}

/** What the next undo restores: a whole package, or one story part of it. */
export interface UndoTarget {
  readonly pkg: OoxmlPackage;
  readonly part?: string;
}

/** Join the edits since the state that an undo restores, so that going back compares nothing. */
function relateToUndo({ pkg: target, part }: UndoTarget, pkg: OoxmlPackage): void {
  const parts =
    part === undefined
      ? changedParts(target, pkg)
      : [{ old: target.parts.get(part), now: pkg.parts.get(part) }];
  for (const { old, now } of parts)
    if (old && now) relateVersions(old.root, now.root, childSplices);
}

/** The change records of one open document. */
export class DocumentChanges {
  private structure = 0;
  private runs = 0;

  /**
   * The revision of the last commit that changed more than text: its characters, and the runs that
   * come with the first of them and go with the last. An answer that depends on no text and on no
   * font holds while this number stands.
   */
  get structureRevision(): number {
    return this.structure;
  }

  /** The revision of the last commit that changed more than the characters of standing runs. */
  get runRevision(): number {
    return this.runs;
  }

  constructor(private pkg: OoxmlPackage) {}

  /** Go on to the package after a commit, and say what the commit changed. */
  record(
    pkg: OoxmlPackage,
    commit: {
      readonly fromRevision: number;
      readonly toRevision: number;
      readonly undoTo: UndoTarget | null;
    }
  ): DocumentChange {
    const before = this.pkg;
    this.pkg = pkg;
    const changed = changedParts(before, pkg);
    for (const { old, now } of changed)
      if (old && now) relateVersions(old.root, now.root, commitChildSplices);
    if (commit.undoTo) relateToUndo(commit.undoTo, pkg);
    const isInParts = sameShell(before, pkg);
    const characters = isInParts ? charactersOf(changed) : null;
    if (!characters) {
      this.runs = commit.toRevision;
      const isText =
        isInParts &&
        changed.length > 0 &&
        changed.every(({ old, now }) => old && now && changesOnlyText(old.root, now.root));
      if (!isText) this.structure = commit.toRevision;
    }
    return { fromRevision: commit.fromRevision, toRevision: commit.toRevision, characters };
  }
}

interface ChangedPart {
  readonly old: OoxmlPart | undefined;
  readonly now: OoxmlPart | undefined;
}

/** Whether two packages have the same relationships, content types and bytes around their parts. */
function sameShell(before: OoxmlPackage, after: OoxmlPackage): boolean {
  for (const name in after) {
    const key = name as keyof OoxmlPackage;
    if (key !== 'parts' && before[key] !== after[key]) return false;
  }
  return true;
}

function charactersOf(changed: readonly ChangedPart[]): readonly CharacterChange[] | null {
  const all: CharacterChange[] = [];
  for (const { old, now } of changed) {
    const inPart = old && now ? characterChanges(old.root, now.root) : null;
    if (!inPart) return null;
    all.push(...inPart);
  }
  return all.length > 0 ? all : null;
}

/** The parts that are not the same object in both packages. */
function changedParts(before: OoxmlPackage, after: OoxmlPackage): ChangedPart[] {
  if (before.parts === after.parts) return [];
  const changed = [];
  for (const [name, now] of after.parts) {
    const old = before.parts.get(name);
    if (old !== now && old?.root !== now.root) changed.push({ old, now });
  }
  for (const [name, old] of before.parts)
    if (!after.parts.has(name)) changed.push({ old, now: undefined });
  return changed;
}
