// What one commit changed in a story, exactly.
//
// Every commit answers this record: typing, a format, a paste, an edit in many places, undo,
// redo, a resolved revision and an update from outside. Readers learn from it what to do; no
// reader compares two versions of a story to find that out.
//
// The edit primitives write the splices (`package/child-edits.ts`). A writer that builds a
// container itself leaves none; the commit then derives them once, by comparing the children by
// identity, and counts that.

import type { ChildSplice } from '../package/child-edits.ts';
import type { CharacterChange } from './character-changes.ts';
import type { StoryFacts } from './story-facts.ts';

/**
 * Children `[from, to)` of a container became `[nextFrom, nextTo)`: places in the container's
 * list before the commit, and in the list after it. The splices of one container are in order
 * and do not touch each other. A child that stands in both ranges under one id is the same block
 * with other content; a table or a control among them has splices of its own.
 */
export interface ContainerSplice extends ChildSplice {
  readonly container: string;
}

/**
 * How far the change of one paragraph reaches.
 * - `text`: runs and their text. The paragraph's properties and facts are the same.
 * - `properties`: its style, spacing, tabs, list or keep rules.
 * - `structure`: it is new or gone, or it stands in another order or container.
 *
 * A split leaves the kept paragraph with its own kind and a new one beside it; a join leaves the
 * kept one and one that is gone. So the kind follows from the two versions alone.
 */
export type ParagraphChangeKind = 'text' | 'properties' | 'structure';

export interface StoryChange {
  /** The part and the story root that hold the change. */
  readonly story: string;
  /** Outermost container first. The same change in the other direction has the ranges swapped. */
  readonly splices: readonly ContainerSplice[];
  readonly paragraphs: ReadonlyMap<string, ParagraphChangeKind>;
  /**
   * The facts that a reader has to read again: the sum differs, or it is the same sum of other
   * notes, fields, marks or headings. A reader of another fact has nothing to do. Other styles
   * or another numbering can change every fact that comes from them; `resources` says so.
   */
  readonly facts: ReadonlySet<keyof StoryFacts>;
  /**
   * A long list was compared to find its splices: at the commit, because the writer left no
   * record, or by a writer that built the whole list and did not say what it changed.
   */
  readonly derived: boolean;
}

/** One commit: the changed stories, and shared parts that many blocks read. */
export interface DocumentChange {
  readonly fromRevision: number;
  readonly toRevision: number;
  readonly origin: 'edit' | 'undo' | 'redo' | 'composition' | 'automation' | 'remote' | 'load';
  readonly stories: readonly StoryChange[];
  readonly resources: ReadonlySet<
    'styles' | 'numbering' | 'settings' | 'theme' | 'fonts' | 'media'
  >;
  /** The texts that changed, when nothing else did; null for every other commit. */
  readonly characters: readonly CharacterChange[] | null;
}
