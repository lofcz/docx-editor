// What happens when a page cannot be filled by the rules. In a test it throws. An app that asks to
// be told (`FlowRules.onFault`) gets a page all the same: first one whose floats move no text and
// whose notes wait for the next page, then one of text alone, then one that ends before the block at
// fault, and at last one that passes over that block. The text goes on, and a part that found no
// place comes on a later page.

import type { PageContent } from '../page-filler.ts';
import type { CarriedNote } from '../flow-token.ts';
import { TablePaginationError } from '../../table-pagination-error.ts';
import type { NoteReference } from '../../boxes/block-box.ts';
import type { NoteRoom } from './page-parts.ts';
import type { PageNotes } from './note-room.ts';

/** The rule that a page could not keep. 'exception' is an error that the engine did not expect. */
export type PageFaultKind =
  | 'empty-page'
  | 'notes-ask-again'
  | 'table-notes-ask-again'
  | 'lost-line'
  | 'table-row'
  | 'exception';

/** How much of its rules the page that stands instead gave up. */
export type PageFaultRemedy =
  'floats-move-nothing' | 'text-alone' | 'page-cut-short' | 'block-passed-over';

/** One page that could not be filled by the rules. It names no document and holds no text. */
export interface PageFault {
  readonly kind: PageFaultKind;
  /** What the page starts with. 'carried': only notes and floats of earlier pages. */
  readonly block: 'paragraph' | 'table' | 'carried';
  readonly remedy: PageFaultRemedy;
  /** What was thrown, for an exception. Its message can hold text of the document. */
  readonly error?: unknown;
}

export class PageFaultError extends Error {
  readonly kind: PageFaultKind;
  /** The nearest line that exists, for a page that starts at one that does not. */
  readonly nearest: number | undefined;
  constructor(kind: PageFaultKind, message: string, nearest?: number) {
    super(message);
    this.name = 'PageFaultError';
    this.kind = kind;
    this.nearest = nearest;
  }
}

export const faultKindOf = (error: unknown): PageFaultKind =>
  error instanceof PageFaultError
    ? error.kind
    : error instanceof TablePaginationError
      ? 'table-row'
      : 'exception';

/** All notes of the page wait for the next one, and take no room from its text. */
export class WaitingNotes implements NoteRoom {
  readonly cites = false;
  private rest: readonly CarriedNote[];

  constructor(
    private readonly notes: PageNotes,
    private readonly start: readonly CarriedNote[]
  ) {
    this.rest = start;
  }

  get bottom(): number {
    return this.notes.height;
  }

  admit(references: readonly NoteReference[]): 'stay' {
    for (const reference of references) {
      const box = this.notes.footnote(reference, this.rest.length - this.start.length);
      if (!box) continue;
      const { scope, node } = box;
      this.rest = [...this.rest, { scope, node, at: null, opened: false }];
    }
    return 'stay';
  }

  mark(): unknown {
    return this.rest;
  }

  reset(mark: unknown): void {
    this.rest = mark as readonly CarriedNote[];
  }

  textEnds(): void {}
  refillAbove(): void {}

  close(): { readonly placed: PageContent['notes']; readonly rest: readonly CarriedNote[] } {
    return { placed: null, rest: this.rest };
  }
}
