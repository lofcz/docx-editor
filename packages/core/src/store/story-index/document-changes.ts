// Follows a document from version to version: one change record per commit, and the story
// indexes that readers asked for, moved on by it.

import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlElement, OoxmlPart } from '../package/ooxml-tree.ts';
import { ORIGIN_IDS } from '../registry/frozen-ids.ts';
import type { DocumentChange } from './story-change.ts';
import { relateStories, storyChanges } from './story-changes.ts';
import { PLAIN_ROLE, type ParagraphRoles } from './story-facts.ts';
import { StoryIndexer, type StoryIndex } from './story-index.ts';

type Resource = DocumentChange['resources'] extends ReadonlySet<infer Name> ? Name : never;

/** Parts that many blocks read, by the name of their root element. */
const RESOURCE_OF_ROOT: Readonly<Record<string, Resource>> = {
  styles: 'styles',
  numbering: 'numbering',
  settings: 'settings',
  theme: 'theme',
  fonts: 'fonts',
};

const ORIGINS: Readonly<Record<string, DocumentChange['origin']>> = {
  [ORIGIN_IDS.mutationUndo]: 'undo',
  [ORIGIN_IDS.mutationRedo]: 'redo',
  [ORIGIN_IDS.mutationRemote]: 'remote',
  [ORIGIN_IDS.mutationAgent]: 'automation',
  [ORIGIN_IDS.mutationServer]: 'automation',
};

/** Reads the styles and the numbering of a package for its paragraphs. */
export type ParagraphRolesOf = (pkg: OoxmlPackage) => ParagraphRoles;

const plainRoles: ParagraphRolesOf = () => () => PLAIN_ROLE;

/** What the next undo restores: a whole package, or one story part of it. */
export interface UndoTarget {
  readonly pkg: OoxmlPackage;
  readonly part?: string;
}

function relateToUndo({ pkg: target, part }: UndoTarget, pkg: OoxmlPackage): void {
  const parts =
    part === undefined
      ? changedParts(target, pkg)
      : [{ old: target.parts.get(part), now: pkg.parts.get(part) }];
  for (const { old, now } of parts) if (old && now) relateStories(old, now);
}

/** The change records and story indexes of one open document. */
export class DocumentChanges {
  private indexer: StoryIndexer;
  /** By the id of the story root; only stories that a reader asked for. */
  private readonly indexes = new Map<string, StoryIndex>();

  constructor(
    private pkg: OoxmlPackage,
    private readonly rolesOf: ParagraphRolesOf = plainRoles
  ) {
    this.indexer = new StoryIndexer(rolesOf(pkg));
  }

  /** The index of a story in the version that the last record leads to. */
  story(root: OoxmlElement): StoryIndex {
    const index = this.indexer.of(root, this.indexes.get(root.id));
    this.indexes.set(root.id, index);
    return index;
  }

  /** The record from the last version to `pkg`, which is the last version from now on. */
  record(
    pkg: OoxmlPackage,
    commit: {
      readonly fromRevision: number;
      readonly toRevision: number;
      readonly origin: string;
      readonly composing?: boolean;
      /** The state that an undo goes back to: the edits since then become one step. */
      readonly undoTo?: UndoTarget | null;
    }
  ): DocumentChange {
    const before = this.pkg;
    this.pkg = pkg;
    const changed = changedParts(before, pkg);
    const resources = new Set<Resource>();
    for (const { old, now } of changed) {
      const resource = RESOURCE_OF_ROOT[(now ?? old)!.root.localName];
      if (resource) resources.add(resource);
    }
    if (before.partBytes !== pkg.partBytes && mediaChanged(before.partBytes, pkg.partBytes))
      resources.add('media');
    const previousIndexer = this.indexer;
    const rolesChanged = resources.has('styles') || resources.has('numbering');
    if (rolesChanged) {
      this.indexer = new StoryIndexer(this.rolesOf(pkg));
      this.indexes.clear();
    }
    const stories = changed.flatMap(({ old, now }) =>
      storyChanges(old, now, this.indexer, previousIndexer)
    );
    for (const { change, root } of stories) {
      const index = this.indexes.get(change.story);
      if (index && root) this.indexes.set(change.story, this.indexer.of(root, index));
      else this.indexes.delete(change.story);
    }
    if (commit.undoTo) relateToUndo(commit.undoTo, pkg);
    return {
      fromRevision: commit.fromRevision,
      toRevision: commit.toRevision,
      origin: commit.composing ? 'composition' : (ORIGINS[commit.origin] ?? 'edit'),
      stories: stories.map(({ change }) => change),
      resources,
    };
  }
}

/** The parts that are not the same object in both packages. */
function changedParts(
  before: OoxmlPackage,
  after: OoxmlPackage
): { readonly old: OoxmlPart | undefined; readonly now: OoxmlPart | undefined }[] {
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

type PartBytes = OoxmlPackage['partBytes'];

function mediaChanged(before: PartBytes, after: PartBytes): boolean {
  const missing = (from: PartBytes, to: PartBytes): boolean => {
    for (const [name, bytes] of from)
      if (name.includes('/media/') && to.get(name) !== bytes) return true;
    return false;
  };
  return missing(before, after) || missing(after, before);
}
