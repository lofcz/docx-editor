// Today's pages with the new box of one paragraph in them.
//
// A plain key gives a paragraph a new box with the profile of the old one. Pagination reads only
// the profile, so every page keeps its blocks, and the fragments of that paragraph take the new
// lines where the old ones stood.
//
// This is a bridge between boxes and the pages of the old driver, and it goes when the page tree
// is filled from boxes (`flow/page-flow.ts`). Until then it takes the paragraphs whose fragments
// are easy to make again. Every other case goes to a pass; the reasons are counted, and each
// names the part of the new core that removes it.
//
// The layout session does not learn of the box. It still describes the last pass, and that is a
// true description of an earlier revision: the next pass compares the document with it and places
// the paragraph then, from the same inputs and with the same result. A pass lays out everything
// between two changed places, so the session may lag behind in one paragraph only: see
// `laggingIn`.

import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { findNode, findNodeInEarlier } from '../store/package/ooxml-edit.ts';
import {
  CONTROL,
  DRAWING,
  FIELD,
  FORMAT_CHANGE,
  MOVE_NODE,
  MOVE_START,
  NESTED_PARAGRAPH,
  NOTE,
  paragraphContentFlags,
} from '../store/package/paragraph-content-flags.ts';
import { hasPredictedHeight } from './block-reservations.ts';
import { placeBodyLine } from './body-line-placement.ts';
import type { PreparedParagraph } from './boxes/paragraph-lines.ts';
import { profileChange } from './boxes/profile-change.ts';
import type { SectionBoxes } from './boxes/section-boxes.ts';
import { showsBodyTextInHeaders } from './character-header-layout.ts';
import { attachContentControlBoundaries } from './content-control-boundary-layout.ts';
import { pagesOf } from './flow/view/pages-of-layout.ts';
import { cellFragments, pagesWithCellText, tableAround } from './kept-cells.ts';
import { keepLayoutFrame } from './layout-frame.ts';
import { carryLayoutReadCaches } from './layout-read-caches.ts';
import type { LayoutSession } from './layout-session.ts';
import type { PendingLine } from './pending-line.ts';
import { markRemovedInMode } from './revision-visibility.ts';
import { paragraphIsRtl } from './rtl-paragraph.ts';
import type { SectionBlocks } from './section-blocks.ts';
import type { PreparedBlock } from './section-prepass-types.ts';
import type { SemanticLayoutOptions } from './semantic-layout-options.ts';
import type {
  LineRecord,
  PageRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
} from './semantic-records.ts';
import { carryPageParagraphNames, rememberSingleOwner } from './story-fragments.ts';

/** The text of one body paragraph changed between two versions of the main part. */
export interface TextChange {
  readonly paragraphId: string;
  readonly before: OoxmlPart;
  readonly after: OoxmlPart;
  readonly revision: number;
  /** The host's room and folds now. Others than those of the last pass need a pass. */
  readonly reservations: SemanticLayoutOptions['blockReservations'];
  readonly collapse: SemanticLayoutOptions['contentControlCollapse'];
  /** What measures text now. With another one than in the last pass that pass is repeated. */
  readonly measurer?: SemanticLayoutOptions['measurer'];
}

export interface KeptPagesUpdate {
  readonly layout: SemanticLayout;
  readonly paragraphId: string;
  /** The pages that show the paragraph, by index. */
  readonly pages: readonly number[];
}

export type KeptPagesRefusal =
  /** A note, a header or a text box. Goes with one flow for every story. */
  | 'not-in-flow'
  /** The flow joins the paragraph with another one, or hides it. Goes with the story index. */
  | 'projected'
  /** Goes when the page flow reads `DocumentChange`. */
  | 'properties'
  /** It holds a field, a drawing, a note, a control or a move. Goes with the reads of boxes. */
  | 'content'
  /** A field or a header shows text of the body. Goes with the reads of boxes. */
  | 'references'
  /** Goes with the page filler, which knows the column. */
  | 'columns'
  /** Goes with the wrap search of the page filler. */
  | 'floats'
  /** A break ends a page here, or the page trims the line or moves the marker. Goes with
   * `BoxPart`. */
  | 'line-kind'
  /** Not a refusal of the bridge: these pages are filled again, by the page filler later. */
  | 'profile'
  /** A row that a pass places again: another height, a list, a merge, a split. Goes with rows as
   * boxes. */
  | 'row'
  /** A widget took other room, a control was folded, or fonts came. Goes with the page filler. */
  | 'view';

const OWN_LAYOUT = FIELD | DRAWING | NESTED_PARAGRAPH | NOTE | CONTROL | MOVE_NODE | MOVE_START;

const propertiesOf = (paragraph: OoxmlElement): OoxmlNode | undefined =>
  paragraph.children.find((child) => child.kind === 'paragraphProperties');

/** Whether text on the page can stand beside something. */
function holdsFloats(page: PageRecord): boolean {
  return Boolean(
    page.anchoredDrawings?.length ||
    page.header?.anchoredDrawings?.length ||
    page.footer?.anchoredDrawings?.length ||
    page.fragments.some((fragment) =>
      fragment.kind === 'table'
        ? fragment.positioned || fragment.floatingWrap
        : fragment.positionedFrame
    )
  );
}

/** Whether a frame around the block has the same bounds with either content. */
function sameBounds(old: ParagraphFragmentRecord, next: ParagraphFragmentRecord): boolean {
  const { x, width } = old.box;
  const staysInside = ({ lines }: ParagraphFragmentRecord): boolean => {
    for (const line of lines)
      for (const span of line.spans) {
        if (span.equation) return false;
        if (span.box.x < x || span.box.x + span.box.width > x + width) return false;
      }
    return true;
  };
  return staysInside(old) && staysInside(next);
}

/** The place of a block among the blocks of its section, searched outward from `near`. */
function placeOf(prepared: readonly PreparedBlock[], id: string, near: number): number {
  const { length } = prepared;
  const start = Math.min(near, length - 1);
  for (let step = 0; step < length; step += 1)
    for (const at of step === 0 ? [start] : [start - step, start + step]) {
      const entry = prepared[at];
      if ((entry?.kind === 'table' ? entry.table : entry?.paragraph)?.id === id) return at;
    }
  return -1;
}

/** The top-level block of a page that shows the paragraph: itself, or the table around it. */
function blockShowing(page: PageRecord, paragraphId: string): string | null {
  for (const fragment of page.fragments)
    if (fragment.kind === 'paragraph' && fragment.paragraphId === paragraphId) return paragraphId;
  return tableAround(page, paragraphId)?.tableId ?? null;
}

interface FoundBlock {
  readonly section: SectionBoxes;
  readonly blocks: SectionBlocks;
  readonly prepared: readonly PreparedBlock[];
  readonly at: number;
}

interface KeptContent {
  readonly paragraphId: string;
  readonly node: OoxmlElement;
}

/** The new pages of a block, by index. */
interface KeptBlock {
  readonly pages: ReadonlyMap<number, PageRecord>;
  readonly node: OoxmlElement;
  readonly boundsMoved: boolean;
}

export class KeptPages {
  /** What the page shows of every body block that got new text since the last pass. */
  private readonly contents = new Map<string, KeptContent>();
  private pass: SemanticLayout | null = null;
  private nearSection: LayoutSession | null = null;
  private nearPlace = 0;
  /** How often each reason sent a text change to a pass. */
  readonly refusals = new Map<KeptPagesRefusal, number>();
  updates = 0;

  /**
   * `shown` with the new text of one paragraph, or null when that needs a pass. `shown` must
   * be the last result of `session`, or what this method made from it.
   */
  update(
    session: LayoutSession,
    shown: SemanticLayout,
    change: TextChange
  ): KeptPagesUpdate | null {
    if (session.previous !== this.pass) {
      this.contents.clear();
      this.pass = session.previous;
    }
    const made = this.make(session, shown, change);
    if (typeof made !== 'string') {
      this.updates += 1;
      return made;
    }
    this.refusals.set(made, (this.refusals.get(made) ?? 0) + 1);
    return null;
  }

  /**
   * The paragraph that `session` still describes with an earlier text, or null. Before a change
   * at another place, the host lays out the document as it is shown.
   */
  laggingIn(session: LayoutSession): string | null {
    if (session.previous !== this.pass) return null;
    return this.contents.values().next().value?.paragraphId ?? null;
  }

  private make(
    session: LayoutSession,
    shown: SemanticLayout,
    { paragraphId, before, after, revision, reservations, collapse, measurer }: TextChange
  ): KeptPagesUpdate | KeptPagesRefusal {
    const pages = pagesOf(shown).indexesNaming(paragraphId);
    const blockId = pages.length > 0 ? blockShowing(shown.pages[pages[0]!]!, paragraphId) : null;
    const found = blockId === null ? null : this.find(session, blockId);
    if (!found) return 'not-in-flow';
    const { section, prepared, at } = found;
    const boxes = section.paragraphs;
    const { options, displayMode, authorFilter, refFields } = boxes.inputs.context;
    if (
      options.blockReservations?.epoch !== reservations?.epoch ||
      options.contentControlCollapse?.token !== collapse?.token ||
      hasPredictedHeight(reservations, paragraphId) ||
      (measurer && measurer !== options.measurer)
    )
      return 'view';
    const was = findNodeInEarlier(after, before, paragraphId);
    const now = findNode(after, paragraphId);
    if (was?.kind !== 'paragraph' || now?.kind !== 'paragraph') return 'not-in-flow';
    if (propertiesOf(was) !== propertiesOf(now)) return 'properties';
    // One recorded change can reach over several paragraphs. The text that goes can be all that it
    // changed, and then no other paragraph shows a mark for it.
    if (paragraphContentFlags(was) & FORMAT_CHANGE) return 'projected';
    if (markRemovedInMode(now, displayMode, authorFilter)) return 'projected';
    if (
      (paragraphContentFlags(was) | paragraphContentFlags(now)) & OWN_LAYOUT ||
      options.fieldCodeRanges?.has(paragraphId) ||
      options.tocLinkStyleRanges?.has(paragraphId) ||
      options.tocFieldChromeParagraphIds?.has(paragraphId) ||
      options.emptyTocPlaceholderParagraphIds?.has(paragraphId) ||
      options.emptyTocSuppressedResultParagraphIds?.has(paragraphId)
    )
      return 'content';
    if (refFields || showsBodyTextInHeaders(session)) return 'references';
    if (section.columns > 1) return 'columns';
    if (pages.some((page) => holdsFloats(shown.pages[page]!))) return 'floats';

    const block = prepared[at]!;
    const made =
      block.kind === 'table'
        ? this.inCell(session, shown, block.table, paragraphId, before, after, pages, found)
        : this.inFlow(session, shown, block, was, now, pages, section);
    if (typeof made === 'string') return made;
    // The page array is copied until the page tree carries the pages.
    const replaced = shown.pages.slice();
    for (const [index, page] of made.pages) replaced[index] = page;
    const withText: SemanticLayout = { ...shown, revision, pages: replaced };
    // A block control takes its bounds from its blocks, and from text that leaves their boxes.
    const layout =
      made.boundsMoved && shown.controlContextToken
        ? attachContentControlBoundaries(withText, after)
        : withText;
    carryLayoutReadCaches(shown, layout);
    if (!made.boundsMoved) keepLayoutFrame(shown, layout);
    this.contents.set(blockId!, { paragraphId, node: made.node });
    return { layout, paragraphId, pages: [...made.pages.keys()] };
  }

  /** The changed pages of a paragraph of the body. */
  private inFlow(
    session: LayoutSession,
    shown: SemanticLayout,
    entry: PreparedParagraph,
    was: OoxmlElement,
    now: OoxmlElement,
    pages: readonly number[],
    section: SectionBoxes
  ): KeptBlock | KeptPagesRefusal {
    const paragraphId = now.id;
    const boxes = section.paragraphs;
    const { measurer, styleCascade } = boxes.inputs.context;
    if (was !== (this.contents.get(paragraphId)?.node ?? entry.paragraph)) return 'projected';
    if (entry.frame) return 'floats';

    const old = boxes.boxOf(entry, was);
    const box = boxes.boxOf(entry, now, old);
    if (profileChange(old.profile, box.profile) === 'different') return 'profile';
    if (box.profile.lines.flags.some((flags) => flags !== 0)) return 'line-kind';

    const lines = boxes.linesOf(box, entry);
    const rtl = paragraphIsRtl(entry.props);
    let { columnX } = section;
    const place = (pendingLine: PendingLine, lineIndex: number, y: number): LineRecord =>
      placeBodyLine({
        pendingLine,
        paragraphId,
        lineIndex,
        isLastLine: lineIndex === lines.length - 1,
        y,
        columnX,
        indentLeft: entry.indent.left,
        available: entry.available,
        rtl,
        alignment: entry.alignment,
        props: entry.props,
        styleCascade,
        measurer,
        clipDrawing: (drawing) => drawing,
      }).record;
    const replaced = new Map<number, PageRecord>();
    let line = 0;
    let boundsMoved = false;
    for (const index of pages) {
      const page = shown.pages[index]!;
      // On a page that another section opened, the column stands off its margin.
      columnX = session.story?.flow.columnLeft(index, paragraphId) ?? section.columnX;
      const fragments = page.fragments.slice();
      for (const [at, was] of fragments.entries()) {
        if (was.kind !== 'paragraph' || was.paragraphId !== paragraphId) continue;
        const first = was.lines[0];
        // A line that opens a page can lose some of its height (`suppress-top-spacing.ts`). A
        // marker follows the baseline of its line, and the text of a centered one.
        if (
          !first ||
          was.outOfFlow ||
          (box.profile.lines.topTrims && first.box.y === 0) ||
          (was.marker &&
            (rtl ||
              was.alignment === 'center' ||
              was.alignment === 'right' ||
              first.baseline !== lines[line]?.baseline))
        )
          return 'line-kind';
        const records = was.lines.map(({ box: { y } }) => place(lines[line]!, line++, y));
        const next: ParagraphFragmentRecord = {
          ...was,
          range: {
            paragraphId,
            start: records[0]!.range.start,
            end: records[records.length - 1]!.range.end,
          },
          lines: records,
        };
        rememberSingleOwner(next);
        boundsMoved ||= !sameBounds(was, next);
        fragments[at] = next;
      }
      const withLines = { ...page, fragments };
      carryPageParagraphNames(page, withLines);
      replaced.set(index, withLines);
    }
    if (line !== lines.length) return 'projected';
    return { pages: replaced, node: now, boundsMoved };
  }

  /** The changed pages of a paragraph in a table of the body. */
  private inCell(
    session: LayoutSession,
    shown: SemanticLayout,
    prepared: OoxmlElement,
    paragraphId: string,
    before: OoxmlPart,
    after: OoxmlPart,
    pages: readonly number[],
    { section, blocks }: FoundBlock
  ): KeptBlock | KeptPagesRefusal {
    const was = findNodeInEarlier(after, before, prepared.id);
    const now = findNode(after, prepared.id);
    if (was?.kind !== 'table' || now?.kind !== 'table' || !section.tables) return 'not-in-flow';
    if (was !== (this.contents.get(prepared.id)?.node ?? prepared)) return 'projected';
    // Room for notes is decided from the lines of all cells.
    if (session.notePageBottomReserves?.size) return 'content';
    const span = { from: pages[0]!, to: pages[pages.length - 1]! };
    const { deps } = section.tables;
    const changed = pagesWithCellText(was, now, shown.pages, span, blocks, deps);
    if (!changed) return 'row';
    let boundsMoved = false;
    for (const [index, page] of changed) {
      const [old, next] = [shown.pages[index]!, page].map((of) => cellFragments(of, paragraphId));
      boundsMoved ||= old!.some((fragment, at) => !next![at] || !sameBounds(fragment, next![at]!));
    }
    return { pages: changed, node: now, boundsMoved };
  }

  /** The section and the place of a body block. */
  private find(session: LayoutSession, blockId: string): FoundBlock | null {
    const sections = session.story?.sections ?? session.multi?.sections ?? [session];
    const near = this.nearSection;
    const ordered = near && sections.includes(near) ? [near, ...sections] : sections;
    for (const section of ordered) {
      const blocks = section.prepass as SectionBlocks | null;
      if (!blocks || !section.boxes) continue;
      const { prepared } = blocks;
      const at = placeOf(prepared, blockId, section === near ? this.nearPlace : 0);
      if (at < 0) continue;
      this.nearSection = section;
      this.nearPlace = at;
      return { section: section.boxes, blocks, prepared, at };
    }
    return null;
  }
}
