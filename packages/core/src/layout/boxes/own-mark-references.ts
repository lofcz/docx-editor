// References to notes whose mark the author writes (`w:customMarkFollows`, CT_FtnEdnRef, ECMA-376
// Part 1, 17.11.14).
//
// Such a mark is text of its own behind the reference. The reference shows nothing, so no span of
// a line names its note. It is read from the document instead.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { customMarkFollows, formatNoteScopeId } from '../../store/package/note-nodes.ts';
import { collectProjectedNoteReferences } from '../../store/package/note-references.ts';
import { NOTE, paragraphContentFlags } from '../../store/package/paragraph-content-flags.ts';
import {
  noteReferenceRevisionContextKey,
  noteReferenceVisible,
} from '../note-reference-visibility.ts';
import { noteInstance } from '../note-projection.ts';
import type { RevisionAuthorFilter, RevisionDisplayMode } from '../revision-projection.ts';
import type { NoteReference } from './block-box.ts';

export type OwnMarkReference = Omit<NoteReference, 'line'>;
/** By the paragraph that holds them. */
export type OwnMarkReferences = ReadonlyMap<string, readonly OwnMarkReference[]>;

const NONE: OwnMarkReferences = new Map();

/** Those of a paragraph, or of all paragraphs in a table, that the view shows. */
export function ownMarkReferences(
  block: OoxmlElement,
  displayMode: RevisionDisplayMode = 'all-markup',
  authorFilter?: RevisionAuthorFilter
): OwnMarkReferences {
  if (block.kind === 'paragraph' && (paragraphContentFlags(block) & NOTE) === 0) return NONE;
  const hits = collectProjectedNoteReferences(
    { name: '', root: block } as Parameters<typeof collectProjectedNoteReferences>[0],
    {
      includeReference: (node, ancestors) =>
        customMarkFollows(node) === true &&
        noteReferenceVisible(ancestors, displayMode, authorFilter),
      projectionKey: `own-mark;${displayMode};${authorFilter?.cacheKey ?? ''}`,
      ancestryKey: noteReferenceRevisionContextKey,
    }
  );
  if (hits.length === 0) return NONE;
  const found = new Map<string, OwnMarkReference[]>();
  for (const { noteKind, noteId, nodeId, paragraphId, atomOffset } of hits) {
    const own = found.get(paragraphId) ?? [];
    // Its note shows no number, whatever number another reference gives the note.
    own.push({
      note: noteInstance(formatNoteScopeId(noteKind, noteId), nodeId),
      offset: atomOffset,
    });
    found.set(paragraphId, own);
  }
  return found;
}

/** `references` with those of `own`, in the order of the text. `starts` are the lines' offsets. */
export function withOwnMarks(
  references: readonly NoteReference[],
  own: readonly OwnMarkReference[] | undefined,
  starts: readonly number[]
): readonly NoteReference[] {
  if (!own || starts.length === 0) return references;
  const placed = own.map((reference) => {
    const below = starts.findIndex((start) => start > reference.offset);
    return { ...reference, line: (below < 0 ? starts.length : below) - 1 };
  });
  return [...references, ...placed].sort((one, other) => one.offset - other.offset);
}
