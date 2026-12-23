// What the page filler may read, and what it promises.
//
// `fillPage` is the only code that decides where a page ends. Its promises:
//
// 1. Pure. The result follows from the token, the blocks and the environment. It never reads
//    the page's own earlier result, nor how often or in which order pages were filled.
// 2. Progress. Each page places a line, a row, or a part of a note or float. A rule that would
//    leave the page empty is dropped for that page.
// 3. One page. Every search (notes, wrap areas, keeps) stays inside the page or inside one
//    balanced region, and each reason may move the end back once.
// 4. One way. During a search notes are only added, room only shrinks, a wrap area only moves
//    down, and an anchor leaves the page at most once. So the search ends.
// 5. Honest reads. Every block it looked at, before the start or ahead of the end, is inside
//    `reads`. Every fact is in the token, the environment or the box.

import type { StoryFacts } from '../../store/story-index/story-facts.ts';
import type { BlockBox, BoxPart, LineProfile } from '../boxes/block-box.ts';
import type { PreparedParagraph } from '../boxes/paragraph-lines.ts';
import type { ExclusionZone } from '../drawing-exclusion.ts';
import type { PageGeometry } from '../page-geometry.ts';
import type { ParagraphFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';
import type { AnchoredDrawingRecord } from '../drawing-layout.ts';
import type { PendingLine } from '../pending-line.ts';
import type { FloatLayout } from './fill/floats/float-layout.ts';
import type { PageNotes } from './fill/note-room.ts';
import type { FlowPlace, FlowToken } from './flow-token.ts';
import type { PageFill } from './page-entry.ts';

/** One block as the filler sees it. */
export interface FlowBlock {
  readonly id: string;
  readonly box: BlockBox;
  /**
   * Space before and after with what the neighbours in the flow take away: contextual spacing
   * and automatic spacing in lists. It does not depend on the page. What a page top or bottom
   * drops of it is the filler's decision.
   */
  readonly space: { readonly before: number; readonly after: number };
  /**
   * Room that the view keeps around the block for a widget of the host: above it, for the widget
   * after its last line, and below both. It belongs to the view, not to the box.
   */
  readonly room?: { readonly top: number; readonly after: number; readonly bottom: number };
  readonly section: string;
  /** First and last block of its section: rules for section marks and closing tables ask. */
  readonly opensSection: boolean;
  readonly closesSection: boolean;
  /**
   * An empty paragraph in front of a page break that another program recorded
   * (`savedBreakAfterMark`). Its line may cross the bottom margin.
   */
  readonly beforeRecordedBreak?: true;
}

/** Reads blocks forward from a place. Every block it hands out counts as read. */
export interface BlockCursor {
  /**
   * The block before the start: spacing, borders and list spacing join with it. It is the
   * current block until the first `next()`.
   */
  readonly before: FlowBlock | undefined;
  /** The block `ahead` places after the current one; undefined after the story's end. */
  peek(ahead: number): FlowBlock | undefined;
  /** Goes on to the next block. The first call answers the block that the page starts in. */
  next(): FlowBlock | undefined;
  /** Answers that need more than a bounded look-ahead come from the story index, as reads. */
  readonly facts: FlowFacts;
}

/** What the pages of a section need to know of it, apart from its blocks. */
export interface SectionFlow {
  /** Relative to the content box of a page of this section. */
  readonly columns: readonly ColumnPlace[];
  /** Lines between the columns (`w:cols/@w:sep`, ECMA-376 Part 1, 17.6.4). */
  readonly separator: boolean;
  /** Its left margin. On a sheet of another section its content moves by the difference. */
  readonly left: number;
  /** It goes on below the section before it, on the same sheet. */
  readonly sharesSheet: boolean;
  /** Endnotes open below the footnotes that go on, and not beside them on each of their sheets. */
  readonly waitsForNotes?: boolean;
  /** Its columns end at one height, because the next section shares the sheet. */
  readonly balances: boolean;
  /** The empty mark that ends it takes no room, because the next section is continuous. */
  readonly markCollapses?: boolean;
  /** That mark stays on the sheet that a page break before it ends. */
  readonly markJoinsBreak?: boolean;
  /** Its page numbers restart here (`w:pgNumType/@w:start`, ECMA-376 Part 1, 17.6.12). */
  readonly restart?: number;
}

export interface ColumnPlace {
  readonly x: number;
  readonly width: number;
}

/**
 * Answers from outside the bounded look-ahead. A changed `w:sectPr` counts as a change of all
 * blocks of its section and of the block before them, so every page that asked is filled again.
 */
export interface FlowFacts {
  section(section: string): SectionFlow;
  /**
   * What the footnotes of a page are measured with: its own, and those that go on from the page
   * before. Absent for a story without footnotes.
   */
  footnotes?(environment: PageEnvironment, height: number): PageNotes;
  /** What the pictures of a page are placed with. Absent for a story without any. */
  floats?(environment: PageEnvironment, height: number): FloatLayout;
  /** The sums before a block: list numbers, note numbers, sections. */
  before(block: string): StoryFacts;
  /** The paragraph that a table positioned on the page or margin is anchored to. */
  anchorOfPositionedTable(table: string): string | undefined;
  /** A float is anchored somewhere in the keep chain that this block opens. */
  keepChainHoldsAnchor(block: string): boolean;
  /** Tables of the next continuous section that this section's last page lays out. */
  hostedTables(section: string): readonly string[];
  /** The run of empty section marks at this block that share one sheet. */
  sectionMarkRun(block: string): number;
}

/** All that a page takes from its place among the pages, and nothing about earlier results. */
export interface PageEnvironment {
  readonly key: string;
  readonly section: string;
  readonly geometry: PageGeometry;
  readonly variant: 'first' | 'even' | 'odd' | 'default';
  /** Room that header and footer take beyond the margins, and what they wrap. */
  readonly headerBottom: number;
  readonly footerTop: number;
  readonly notesRestart: 'continuous' | 'section' | 'page';
  /**
   * What stands on the sheet before its text and moves it: objects of the header and footer,
   * relative to the corner of the text area (`standing-zones.ts`).
   */
  readonly standing?: readonly ExclusionZone[];
  /**
   * A blank sheet has to stand before the page, so that its section opens on an odd or an even
   * page. The filler answers it as a page of its own, unless the token says that it stands there.
   */
  readonly needsBlank?: true;
  /** The number that the page restarts at, and what this environment read of its place. */
  readonly place?: Pick<PageFill<unknown>, 'restart' | 'parity' | 'sequenceParity' | 'sheetParity'>;
  /**
   * The first sheet of the document is 0, the second 1, the third 0 again. A page that uses it
   * says so (`sheetParity`), because the key does not hold it.
   */
  readonly sheet?: 0 | 1;
  /**
   * The header shows text of the page. Asked with the filled page: another environment when the
   * header needs another height with that text. After the first answer the header only grows, so
   * this ends.
   */
  settle?(placed: readonly PlacedBox[]): PageEnvironment | null;
}

/** Lines of one paragraph broken beside the floats of one page. */
export interface LinesBeside {
  readonly lines: LineProfile;
  /** Empty height above each line, where no text fits beside a float. */
  readonly skips: ArrayLike<number> | null;
  /** The lines themselves, from the start of the part to the end of the paragraph. */
  readonly broken: readonly PendingLine[];
  /** The paragraph as it was prepared for them: for this column, or out of a refused frame. */
  readonly entry: PreparedParagraph;
}

export interface PlacedBox extends BoxPart {
  readonly block: string;
  readonly column: number;
  /**
   * Top of the part, relative to the page's content box. The first line follows below
   * `spaceBefore` and `ruleRoom`.
   */
  readonly y: number;
  /**
   * A leading break line on a full page stands over the last lines, out of the flow. This is
   * where it would stand with room, which its shading needs.
   */
  readonly keptBelow?: number;
  /**
   * The empty mark that ends a section takes no height here: before a section on the same sheet,
   * or below the last line that fits. It stands over the place where the flow goes on.
   */
  readonly outOfFlow?: true;
  /** The page's own lines, where a float narrows them. They stay with the page, not the box. */
  readonly beside?: LinesBeside;
  /** The rows of a table that stands beside floats or anchors some: they hold for this page only. */
  readonly ownRows?: true;
}

/** A run of text on a page in the columns of one section. */
export interface PageRegion {
  readonly section: string;
  /** Where its parts start in `placed`. */
  readonly first: number;
  readonly top: number;
  readonly bottom: number;
  readonly columns: readonly ColumnPlace[];
  readonly separator: boolean;
}

/** A piece of a note on one page. */
export interface PlacedNote {
  readonly scope: string;
  /** Null at the note's start. */
  readonly from: FlowPlace | null;
  /** Null when the note ends on this page. */
  readonly to: FlowPlace | null;
  /** An earlier page holds the text that opens the note. */
  readonly opened: boolean;
  /** Relative to the page's content box. */
  readonly y: number;
  readonly height: number;
}

export interface PlacedNotes {
  readonly separator: 'separator' | 'continuationSeparator';
  /** Relative to the page's content box. The separator stands here, the notes below it. */
  readonly top: number;
  readonly height: number;
  /** A note goes on over the page, and the document has a notice for that. */
  readonly notice: boolean;
  readonly pieces: readonly PlacedNote[];
}

export interface PageContent {
  /** The text area on the sheet, where a header with text of the page decided it. */
  readonly area?: { readonly top: number; readonly height: number };
  readonly placed: readonly PlacedBox[];
  readonly regions: readonly PageRegion[];
  /** The footnotes at the foot of the page, with their separator above. */
  readonly notes: PlacedNotes | null;
  readonly floats: readonly {
    readonly id: string;
    readonly x: number;
    readonly y: number;
    /** A picture as paint takes it. */
    readonly record?: AnchoredDrawingRecord;
    /** A paragraph of a text frame, or a positioned table. In the order of the page it comes before its anchor. */
    readonly fragment?: ParagraphFragmentRecord | TableFragmentRecord;
    /** A table between paragraphs of its text frame. It keeps its place among them. */
    readonly inFrame?: boolean;
  }[];
  /**
   * Why the search moved the page's end back, for tests and for the routes report. `over` is a
   * line that stands over its float, since no page has room for it below.
   */
  readonly retreats: readonly (
    'notes' | 'wrap' | 'keep' | 'widow' | 'anchor' | 'balance' | 'over'
  )[];
}

/**
 * The filler of one document. It is made with the settings that hold for all its pages, such as
 * the compatibility mode, how spaces add up, and where a paragraph mark after a page break
 * goes. Other settings make another filler, and every page is filled again.
 */
export type PageFiller<Rules> = (rules: Rules) => FillPage;

export type FillPage = (
  start: FlowToken,
  cursor: BlockCursor,
  environment: PageEnvironment
) => PageFill<PageContent>;
