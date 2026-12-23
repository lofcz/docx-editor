import { formatNoteScopeId, type NoteKind } from '../store/package/note-nodes.ts';

export interface PageRefHit {
  readonly noteKind: NoteKind;
  readonly noteId: number;
  /** The reference in the document. */
  readonly nodeId?: string;
  readonly paragraphId: string;
  /** Canonical UTF-16 atom offset within the paragraph. */
  readonly atomOffset: number;
  readonly customMarkFollows: boolean;
  readonly sectionIndex: number;
}

/** The section that refers to each note, by note scope. */
export const noteReferenceSections = (hits: readonly PageRefHit[]): ReadonlyMap<string, number> =>
  new Map(
    hits.map(({ noteKind, noteId, sectionIndex }) => [
      formatNoteScopeId(noteKind, noteId),
      sectionIndex,
    ])
  );
