// What one commit changed in a story, exactly.
//
// Every commit answers this record: typing, a format, a paste, an edit in many places, undo,
// redo, a resolved revision and an update from outside. Readers learn from it what to do; no
// reader compares two versions of a story to find that out.
//
// The edit primitives write the splices. A writer that builds a container itself leaves none;
// the commit then derives them once, by comparing the children by identity, and counts that.

import type { StoryFacts } from './story-facts.ts';

/** Children `[from, to)` of a container became `[nextFrom, nextTo)`. */
export interface ContainerSplice {
  readonly container: string;
  readonly from: number;
  readonly to: number;
  readonly nextFrom: number;
  readonly nextTo: number;
}

/**
 * How far the change of one paragraph reaches.
 * - `text`: runs and their text. The paragraph's properties and facts are the same.
 * - `properties`: its style, spacing, tabs, list or keep rules.
 * - `structure`: it is new, gone, split, joined or moved.
 */
export type ParagraphChangeKind = 'text' | 'properties' | 'structure';

export interface StoryChange {
  /** The part and the story root that hold the change. */
  readonly story: string;
  /** Outermost container first; positions of a later splice count the earlier ones. */
  readonly splices: readonly ContainerSplice[];
  readonly paragraphs: ReadonlyMap<string, ParagraphChangeKind>;
  /** The facts whose sums differ. A reader of another fact has nothing to do. */
  readonly facts: ReadonlySet<keyof StoryFacts>;
  /** The splices were found by comparison, because the writer left no record. */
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
}
