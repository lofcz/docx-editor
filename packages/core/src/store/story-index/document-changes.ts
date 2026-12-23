// Follows a document from version to version: one change record per commit, and the story
// indexes that readers asked for, moved on by it.

import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlElement, OoxmlPart } from '../package/ooxml-tree.ts';
import { ORIGIN_IDS } from '../registry/frozen-ids.ts';
import { changesOnlyText, characterChanges, type CharacterChange } from './character-changes.ts';
import type { DocumentChange } from './story-change.ts';
import { relateStories, storyChanges } from './story-changes.ts';
import { PLAIN_ROLE, type ParagraphRoles } from './story-facts.ts';
import type { ListCounters, ListItem } from './list-state.ts';
import { ListNumbers } from './list-numbers.ts';
import { ListRenumbering } from './list-renumbering.ts';
import { StoryIndexer, type StoryIndex } from './story-index.ts';
import { isContinued, type StoryPlace } from './story-places.ts';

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

/** Without a reader of the styles: the records need roles, but nobody may read them. */
const NO_ROLES: ParagraphRoles = {
  of: () => PLAIN_ROLE,
  changedSince: () => new Set(),
  continuedCells: () => new Set(),
};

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

/** A paragraph's place in its list, and the nine counters after it. */
export interface CountedItem {
  readonly item: ListItem;
  readonly counters: ListCounters;
}

interface StoryNumbers {
  readonly numbers: ListNumbers;
  readonly renumbering: ListRenumbering;
}

/** The change records and story indexes of one open document. */
export class DocumentChanges {
  private indexer: StoryIndexer;
  /** By the id of the story root; only stories that a reader asked for. */
  private readonly indexes = new Map<string, StoryIndex>();
  private readonly numbers = new Map<string, StoryNumbers>();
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

  constructor(
    private pkg: OoxmlPackage,
    private rolesOf: ParagraphRolesOf | undefined
  ) {
    this.indexer = new StoryIndexer(rolesOf ? rolesOf(pkg) : NO_ROLES);
  }

  /**
   * Read what the styles and the numbering say of a paragraph through `rolesOf`. The first reader
   * stays: a second view of the document finds the indexes of the first.
   */
  readRoles(rolesOf: ParagraphRolesOf): void {
    if (this.rolesOf) return;
    this.rolesOf = rolesOf;
    this.indexer = new StoryIndexer(rolesOf(this.pkg));
    this.indexes.clear();
    this.numbers.clear();
  }

  /** The index of a story in the version that the last record leads to. */
  story(root: OoxmlElement): StoryIndex {
    if (!this.rolesOf)
      throw new Error('The story index needs a reader of the styles: DocumentChanges.readRoles.');
    const index = this.indexer.of(root, this.indexes.get(root.id));
    this.indexes.set(root.id, index);
    return index;
  }

  /**
   * The list item at a place of a story, with the counters after it. Null for a paragraph that
   * counts in no list. A story with `listExceptions` needs a walk instead.
   */
  listCounters(root: OoxmlElement, place: StoryPlace): CountedItem | null {
    const story = this.story(root);
    const { node, facts } = place.block;
    if (node.kind !== 'paragraph' || isContinued(place)) return null;
    const item = this.indexer.roles.of(node).list;
    if (item === undefined) void facts.lists.used;
    if (!item) return null;
    return { item, counters: this.numbersOf(root, story).numbers.at(place, item) };
  }

  /**
   * The list items whose numbers can differ from those before the last changes, in the order of
   * each list. A reader that keeps numbers calls `next` until it is null, at any pace: what it
   * leaves waits here, also over further changes. The first call for a story starts with nothing
   * to tell, because its reader has read no number yet.
   */
  renumbered(root: OoxmlElement): ListRenumbering {
    return this.numbersOf(root, this.story(root)).renumbering;
  }

  private numbersOf(root: OoxmlElement, story: StoryIndex): StoryNumbers {
    let known = this.numbers.get(root.id);
    if (!known) {
      const itemOf = ({ block: { node } }: StoryPlace): ListItem | null =>
        node.kind === 'paragraph' ? (this.indexer.roles.of(node).list ?? null) : null;
      const numbers = new ListNumbers(itemOf);
      numbers.follow(story);
      known = { numbers, renumbering: new ListRenumbering(story, numbers, itemOf) };
      this.numbers.set(root.id, known);
    }
    return known;
  }

  /** Other styles or numbering: read the paragraphs again that use what really changed. */
  private moveRoles(pkg: OoxmlPackage): void {
    if (!this.rolesOf) return;
    const roles = this.rolesOf(pkg);
    const changed = roles.changedSince(this.indexer.roles);
    this.indexer = new StoryIndexer(roles);
    for (const [story, index] of this.indexes) {
      if (changed) this.indexes.set(story, this.indexer.adopt(index, changed));
      else this.indexes.delete(story);
    }
    // The items are other objects now, and a `w:num` can restart where it did not before.
    if (changed?.size === 0) return;
    const numbered = [...this.numbers.keys()];
    this.numbers.clear();
    for (const story of numbered) {
      const index = this.indexes.get(story);
      if (index) this.numbersOf(index.container, index).renumbering.restart();
    }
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
    if (resources.has('styles') || resources.has('numbering') || resources.has('settings'))
      this.moveRoles(pkg);
    const { indexer } = this;
    const readStories = () =>
      changed.flatMap(({ old, now }) => storyChanges(old, now, indexer, previousIndexer));
    // Without an index to move on, the stories are compared when somebody asks for them.
    const followed = this.indexes.size > 0 ? readStories() : null;
    for (const { change, root, restarts } of followed ?? []) {
      const index = this.indexes.get(change.story);
      if (!index || !root) {
        this.indexes.delete(change.story);
        this.numbers.delete(change.story);
        continue;
      }
      const next = this.indexer.of(root, index);
      this.indexes.set(change.story, next);
      this.numbers.get(change.story)?.renumbering.follow(next, restarts);
    }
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
    let stories: DocumentChange['stories'] | null = null;
    return {
      fromRevision: commit.fromRevision,
      toRevision: commit.toRevision,
      origin: commit.composing ? 'composition' : (ORIGINS[commit.origin] ?? 'edit'),
      get stories() {
        return (stories ??= (followed ?? readStories()).map(({ change }) => change));
      },
      resources,
      characters,
    };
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

type PartBytes = OoxmlPackage['partBytes'];

function mediaChanged(before: PartBytes, after: PartBytes): boolean {
  const missing = (from: PartBytes, to: PartBytes): boolean => {
    for (const [name, bytes] of from)
      if (name.includes('/media/') && to.get(name) !== bytes) return true;
    return false;
  };
  return missing(before, after) || missing(after, before);
}
