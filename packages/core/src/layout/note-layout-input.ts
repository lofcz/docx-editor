// What the notes of a document are laid out from, completed from the body's options.

import type { OoxmlPart } from '@docx-editor.dev/core/store';
import type {
  ResolvedEndnoteProperties,
  ResolvedFootnoteProperties,
} from '../store/package/note-properties.ts';
import type { ParagraphLayoutCache } from './layout-cache.ts';
import type { NoteStoryDrawings } from './note-layout.ts';
import type { PendingLine } from './paragraph-flow.ts';
import type { RevisionAuthorFilter, RevisionDisplayMode } from './revision-projection.ts';
import type { TextMeasurer } from './semantic-records.ts';
import type { StyleCascadeTable } from './style-cascade.ts';

/**
 * Everything note pagination needs: the note parts, and the per-section properties governing
 * them.
 *
 * Per-SECTION because numbering, restart rules and placement are all section properties — one
 * document can restart footnote numbering at every section and end notes at the document end.
 */
export interface NotesLayoutInput {
  readonly footnotesPart: OoxmlPart | null;
  readonly endnotesPart: OoxmlPart | null;
  /**
   * The ids in the special footnote list of settings.xml (`w:footnotePr/w:footnote`,
   * CT_FtnEdnSepRef; ECMA-376 Part 1, 17.11.9). A continuation notice footnote applies only
   * when the list names its id. `createDocumentNotesInput` always sets it; an input without
   * it applies the continuation notice of the footnotes part.
   * @internal
   */
  readonly listedSpecialFootnoteIds?: readonly number[];
  /** Per-section resolved footnote properties (index-aligned with document sections). */
  readonly footnotePropsBySection: readonly ResolvedFootnoteProperties[];
  /** Per-section resolved endnote properties. */
  readonly endnotePropsBySection: readonly ResolvedEndnoteProperties[];
  /**
   * Properties of a section with none of its own: the defaults, plus the settings.xml endnote
   * position. The fallback when the document has no enumerated sections.
   */
  readonly documentFootnoteProps: ResolvedFootnoteProperties;
  readonly documentEndnoteProps: ResolvedEndnoteProperties;
  readonly measurer: TextMeasurer;
  readonly producer: string;
  readonly cache?: ParagraphLayoutCache<readonly PendingLine[]>;
  readonly styleCascade?: StyleCascadeTable;
  /** `numbering.xml`, so a `w:numPr` paragraph inside a note resolves a marker. */
  readonly numberingIndex?: import('./numbering-index.ts').NumberingIndex;
  /** Per-section active line-grid pitch in points; note lines snap to their section's grid. */
  readonly lineGridPitchBySection?: readonly (number | undefined)[];
  readonly defaultTabStopPt?: number;
  readonly compatibilityMode?: number;
  readonly displayMode?: RevisionDisplayMode;
  readonly revisionAuthorFilter?: RevisionAuthorFilter;
  /**
   * Link projector seams, same as the body walk's. Normally injected by `semantic-layout`
   * from its own options, so a note's `w:hyperlink` / HYPERLINK field carries the same
   * sanitized record a body one does instead of painting dead text.
   */
  readonly projectLink?: import('./field-pieces.ts').HyperlinkProjector;
  /**
   * Per notes-part link projector, preferred over `projectLink`: a `w:hyperlink` inside
   * `/word/footnotes.xml` or `/word/endnotes.xml` declares its `r:id` in that part's own
   * `.rels`, not the body part's. The surface supplies this; the inherited body projector
   * remains only a fallback for callers without per-part resolution.
   */
  readonly projectLinkForPart?: (
    ownerPartName: string
  ) => import('./field-pieces.ts').HyperlinkProjector | undefined;
  /**
   * Content token over the notes parts' relationship records, standing in for
   * {@link projectLinkForPart}'s closure in the notes-pass memo. The projector reads
   * relationship state the pinned part identity cannot see move: a replicated rels-only
   * change lands without splicing the notes part, so only a content token catches it.
   * Required whenever `projectLinkForPart` is supplied — without it the memo is disabled,
   * the same fail-closed rule `drawingsForPart` follows through `drawingLayoutEpoch`.
   */
  readonly linkRelsEpoch?: string;
  /** Per-notes-part paragraph identity for projected links and metadata fields. */
  readonly projectionTokenForParagraphForPart?: (
    ownerPartName: string,
    paragraph: import('@docx-editor.dev/core/store').OoxmlNode
  ) => string;
  /** Memoized table aggregate counterpart to `projectionTokenForParagraphForPart`. */
  readonly projectionTokenForTableForPart?: (
    ownerPartName: string,
    table: import('@docx-editor.dev/core/store').OoxmlNode
  ) => string;
  /** Combined notes-part freshness signal; outer memo only, never a paragraph producer. */
  readonly projectionEpoch?: string;
  readonly projectFieldLink?: import('./field-pieces.ts').FieldLinkProjector;
  /** Field-code inspection projection. @internal */
  readonly showFieldCodes?: boolean;
  /** Document properties for a document-property field inside a note story. */
  readonly documentProperties?: import('@docx-editor.dev/core/store').DocumentProperties;
  /**
   * The document's resolved REF inputs, so a footnote's cross-reference paints the live
   * value the body paints. Normally injected by `semantic-layout` from the context it built
   * over the body and note stories; its values token joins the notes-pass fingerprint so a
   * renumbering edit repaints the notes that cite the renumbered target.
   */
  readonly refFields?: import('./field-ref.ts').RefFieldContext;
  /**
   * Inline drawing support per notes part. Absent means note paragraphs flow without
   * drawing records, which is what a headless caller with no image port wants.
   */
  readonly drawingsForPart?: (ownerPartName: string) => NoteStoryDrawings | undefined;
  /**
   * Part-level drawing epoch covering the notes parts, standing in for
   * {@link drawingsForPart}'s closure in the notes-pass memo (the closure is rebuilt per
   * pass, so only an epoch can say "the drawing state did not move"). A caller that
   * supplies `drawingsForPart` without this keeps the rebuild path.
   */
  readonly drawingLayoutEpoch?: string;
}

/**
 * Note stories run the same paragraph walk as the body, so they inherit the body's link
 * projector seams and document properties unless the notes input pinned its own — without which
 * a `w:hyperlink`, HYPERLINK field, or document-property field in a footnote painted as dead or
 * blank text while the body's twin resolved.
 */
export function inheritNotesLayoutInput(
  notes: NotesLayoutInput,
  body: {
    readonly projectLink?: NotesLayoutInput['projectLink'];
    readonly projectFieldLink?: NotesLayoutInput['projectFieldLink'];
    /** Field-code inspection projection. @internal */
    readonly showFieldCodes?: boolean;
    readonly documentProperties?: NotesLayoutInput['documentProperties'];
    readonly refFields?: NotesLayoutInput['refFields'];
    readonly displayMode?: NotesLayoutInput['displayMode'];
    readonly revisionAuthorFilter?: NotesLayoutInput['revisionAuthorFilter'];
  }
): NotesLayoutInput {
  const projectLink = notes.projectLink ?? body.projectLink;
  const projectFieldLink = notes.projectFieldLink ?? body.projectFieldLink;
  const documentProperties = notes.documentProperties ?? body.documentProperties;
  const refFields = notes.refFields ?? body.refFields;
  const displayMode = notes.displayMode ?? body.displayMode;
  const revisionAuthorFilter = notes.revisionAuthorFilter ?? body.revisionAuthorFilter;
  return {
    ...notes,
    ...(projectLink ? { projectLink } : {}),
    ...(projectFieldLink ? { projectFieldLink } : {}),
    showFieldCodes: notes.showFieldCodes ?? body.showFieldCodes,
    ...(documentProperties ? { documentProperties } : {}),
    ...(refFields ? { refFields } : {}),
    ...(displayMode ? { displayMode } : {}),
    ...(revisionAuthorFilter ? { revisionAuthorFilter } : {}),
  };
}
