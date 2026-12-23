// The continuation notice footnote (`w:footnote w:type="continuationNotice"`, CT_FtnEdn with
// ST_FtnEdn; ECMA-376 Part 1, 17.11.10 and 17.18.33): the story a footnote area shows below
// its notes on a page where a note continues.
//
// Two rules decide whether an area takes the height of that story:
//
// - The settings list. A special footnote that `w:footnotePr/w:footnote` in settings.xml does
//   not name is not loaded (CT_FtnEdnSepRef; Part 1, 17.11.9), so it takes no room and paints
//   nothing, in every compatibility mode. Only the notice has this check here: the separator
//   and continuation separator stories (`findSeparatorNote`) do not read the list.
// - The compatibility mode. In the legacy modes every footnote area keeps the height of the
//   notice below its last note, whether a note continues or not (`noteAreaKeepsNoticeRoom`).
//   The notice paints in that room on a page where a note continues. From mode 15 on, only an
//   area with a continuing note takes the height.
//
// The height is the flow height of the whole story: every paragraph with its line height, its
// space before, and its space after. A paragraph at the end of the story that shows nothing
// and has a hidden mark (`w:vanish` in `w:pPr/w:rPr`; Part 1, 17.3.1.29 and 17.3.2.41) has
// no height (`withoutTrailingHiddenMarkParagraphs`), so a story of hidden marks alone is no
// notice.

import { noteIdOf } from '../store/package/note-nodes.ts';
import { hasCompatibilityRule } from './compatibility/compatibility-rules.ts';
import {
  findSpecialNote,
  layoutNoteCached,
  type LayoutNoteStoryOptions,
  type NoteLayoutFallbackReason,
  type NoteStoryLayout,
  type NoteStoryLayoutCache,
} from './note-layout.ts';
import type { NotesLayoutInput } from './note-layout-input.ts';
import { MIN_FOOTNOTE_BODY_BAND_PT } from './note-body-band.ts';
import type { NoteAreaRecord } from './semantic-records.ts';

/** The inputs that say whether a document has a continuation notice in use. */
export type ContinuationNoticeSource = Pick<
  NotesLayoutInput,
  'footnotesPart' | 'listedSpecialFootnoteIds'
>;

/**
 * The continuation notice in use, laid out at `width`, including the flow height of empty
 * paragraphs. Undefined when the document has none, when the settings list does not name it,
 * or when it is too tall to place.
 */
export function footnoteContinuationNotice(
  source: ContinuationNoticeSource,
  width: number,
  contentHeight: number,
  opts: LayoutNoteStoryOptions,
  cache?: NoteStoryLayoutCache,
  reasons?: { push(reason: NoteLayoutFallbackReason): unknown }
): NoteStoryLayout | undefined {
  const part = source.footnotesPart;
  if (!part) return undefined;
  const node = findSpecialNote(part, 'continuationNotice');
  const id = node ? noteIdOf(node) : null;
  if (id === null) return undefined;
  // A hand-built input without the list keeps the notice of the footnotes part.
  const listed = source.listedSpecialFootnoteIds;
  if (listed !== undefined && !listed.includes(id)) return undefined;
  const laid = layoutNoteCached(part, id, width, opts, cache);
  if (!laid || laid.flowHeight <= 0) return undefined;
  // An unplaceable notice must not consume every overflow sheet without note progress.
  if (laid.fallbackReason || laid.flowHeight >= contentHeight - MIN_FOOTNOTE_BODY_BAND_PT) {
    reasons?.push('note-continuation-notice-height-cap');
    return undefined;
  }
  return laid;
}

/** Whether every footnote area keeps the notice height, or only one with a continuing note. */
export function noteAreaKeepsNoticeRoom(compatibilityMode: number | undefined): boolean {
  return hasCompatibilityRule(compatibilityMode, 'noteAreaKeepsNoticeRoom');
}

export function placeContinuationNotice(
  notice: NoteStoryLayout | undefined,
  x: number,
  y: number,
  width: number
): Pick<NoteAreaRecord, 'continuationNotice'> {
  return notice
    ? {
        continuationNotice: {
          kind: 'continuationNotice',
          box: { x, y, width, height: notice.flowHeight },
          fragments: notice.fragments,
          synthetic: false,
        },
      }
    : {};
}
