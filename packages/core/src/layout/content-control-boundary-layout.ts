// Content-control boundary records over a laid-out document.
//
// Turns the tree's content controls plus the placed page geometry into per-control (and
// per-page) boundary rectangles for chrome. Everything here is incremental-friendly: parts
// and page records are immutable, so control collection memoizes per part and placed
// geometry memoizes per page object — a typing pass that reuses 675 of 677 pages walks the
// spans of the two pages it rebuilt, not the whole document.

import { withoutContentControls } from './content-control-quiet-pass.ts';
import { weakRefOf, type WeakRefOf } from '../store/package/weak-ref.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { paragraphContentBounds } from './paragraph-content-bounds.ts';
import { lineCountOf } from './late-lines.ts';
import { linesOfUnneededTable, tableFragmentFacts } from './table-fragment-facts.ts';
import { storyRootsOf } from '../store/package/story-blocks.ts';
import {
  contentControlContentChildren,
  isContentControl,
} from '../store/package/content-control-walk.ts';
import {
  contentControlPropertiesOf,
  mapContentControlType,
  propertyChild,
  propertyVal,
} from './content-control-properties.ts';
import {
  effectiveContentControlLock,
  unionLayoutBoxes,
  type BlockFragmentRecord,
  type ContentControlBoundaryRecord,
  type ContentControlGeometryFragment,
  type LayoutBox,
  type PageRecord,
  type SemanticLayout,
  type ParagraphFragmentRecord,
  type TableFragmentRecord,
} from './semantic-records.ts';

import { contentControlContextToken } from './content-control-context-token.ts';
import {
  boundaryParts,
  controlIndexOver,
  sameGeometryFragments,
  sameLayoutBox,
  type ControlChange,
  type ControlIndex,
} from './content-control-boundary-parts.ts';
import { collectedControlIndexOf, type CollectedControl } from './content-control-collection.ts';
import { placeControls, type ControlPlacement } from './content-control-placement.ts';
import { modelRangeOf, sameModelRange } from './content-control-model-range.ts';
import { depthBelowGlyphs } from './run-text-effect-extent.ts';
import { equationPaintField } from './equation-paint-box.ts';
import {
  fragmentsForBlockControl,
  paragraphPaintField,
  tablePaintField,
  type PlacedBlockBox,
} from './content-control-block-fragments.ts';

export { collectedControlIndexOf, contentControlContextToken };

interface PlacedSpanBox {
  readonly pageIndex: number;
  /** The painted extent, when the span paints past its band (an equation). */
  readonly paintBox?: LayoutBox;
  readonly paragraphId: string;
  readonly start: number;
  readonly end: number;
  /**
   * Ordinal of the line this span sits on, so inline-control fragments can union per LINE.
   * Uniting per page gave a wrapped control one rectangle covering everything between its
   * first and last line, including neighbouring words. Composed as page index × 2^20 plus
   * the line's ordinal WITHIN its page, which keeps document order sortable while letting
   * an unchanged page's contribution be reused verbatim when other pages move.
   */
  readonly line: number;
  /**
   * The span's TEXT extent: the raw span box dropped by the line's leading. Span boxes sit
   * at the line-box top, but non-single `w:spacing` puts the whole leading ABOVE the glyphs,
   * so a boundary built from raw boxes tints the gap over the text and misses the text
   * itself.
   */
  readonly box: LayoutBox;
}

/**
 * Deterministic work accounting for boundary generation.
 *
 * This is intentionally local to the layout implementation (it is not re-exported by the
 * package entry point). Tests use it to pin resource growth without depending on wall time.
 */
export interface ContentControlBoundaryWork {
  geometryEntries: number;
  blockLookups: number;
  blockCandidates: number;
  paragraphLookups: number;
  spanCandidates: number;
  pageFragments: number;
}

interface PlacedGeometryIndex {
  readonly blocksById: ReadonlyMap<string, readonly PlacedBlockBox[]>;
  readonly spansByParagraph: ReadonlyMap<string, readonly PlacedSpanBox[]>;
  /**
   * Paragraphs whose spans are NOT one ascending run, so the binary search below cannot be used.
   *
   * A body paragraph is emitted once, in source order, even when it wraps across a page: its
   * later text is on the later page, so the array stays ascending. ONE HEADER STORY IS ATTACHED
   * TO EVERY PAGE IT APPLIES TO, so a header paragraph's array is that ascending run repeated
   * once per page. Binary-searching it lands arbitrarily and the `start >= end` break stops
   * early — measured as an inline control in a repeated header getting geometry on page 1 and
   * nowhere else, so its outline drew once and `contentControlAtPoint` missed it everywhere
   * after.
   *
   * Recorded at build time rather than detected per lookup: the builder already walks every
   * span in order, and a control-heavy template does many lookups per build.
   */
  readonly repeatedParagraphs: ReadonlySet<string>;
}

/** More lines than one page can carry; keeps composite line keys ordered across pages. */
const PAGE_LINE_ORDINAL_SPAN = 1 << 20;

interface PageGeometryContribution {
  readonly blocks: readonly PlacedBlockBox[];
  readonly spans: readonly PlacedSpanBox[];
}

interface KnownContribution {
  /**
   * The last index of controls that asks for these blocks of the page (`ControlIndex.version`).
   * Pages can share a contribution, but each has its own version: an undo brings a page back, and
   * the controls that came in between can stand on other blocks of it.
   */
  version: number;
  readonly contribution: PageGeometryContribution;
}

/**
 * Per-page geometry contributions, memoized on the immutable page record.
 *
 * A page owns its fragments and its index, so its contribution follows from the page and from
 * the blocks that controls ask for. It stays for another index that asks for the same blocks of
 * this page.
 */
const pageGeometryContributions = new WeakMap<PageRecord, KnownContribution>();

/** The lists of blocks on a page that controls can stand on: its text, its header, its footer. */
const listsOn = ({ fragments, header, footer }: PageRecord): PageRecord['fragments'][] => [
  fragments,
  ...[header, footer].flatMap((story) => (story ? [story.fragments] : [])),
];

/** Whether a list of blocks shows one of them. */
function showsAny(blocks: PageRecord['fragments'], ids: ReadonlySet<string>): boolean {
  if (ids.size === 0) return false;
  const inTable = (table: TableFragmentRecord): boolean => {
    if (ids.has(table.tableId)) return true;
    const { paragraphIds, nestedTableIds } = tableFragmentFacts(table);
    for (const id of ids) if (paragraphIds.has(id) || nestedTableIds.has(id)) return true;
    return false;
  };
  const shows = (fragment: BlockFragmentRecord): boolean =>
    fragment.kind === 'table' ? inTable(fragment) : ids.has(fragment.paragraphId);
  return blocks.some(shows);
}

const pageShowsAny = (page: PageRecord, ids: ReadonlySet<string>): boolean =>
  listsOn(page).some((list) => showsAny(list, ids));

/**
 * The lists of blocks on which no control stands, with the version of the index that says so and
 * the number of their lines. A page that goes to another index keeps its list, and then nobody
 * reads its blocks again.
 */
const withoutControls = new WeakMap<
  PageRecord['fragments'],
  { version: number; readonly lines: number }
>();

/** The lines of a list on which no control stands. Null when its blocks have to be read. */
function linesWithoutControl(
  blocks: PageRecord['fragments'],
  index: ControlIndex,
  last: ControlIndex | undefined,
  change: ControlChange | null
): number | null {
  const known = withoutControls.get(blocks);
  if (!known) return null;
  if (known.version !== index.version) {
    if (!change || known.version !== last?.version || showsAny(blocks, change.come)) return null;
    known.version = index.version;
  }
  return known.lines;
}

/** Where a paragraph of a block control stands, kept with its record. */
const placedParagraphs = new WeakMap<
  ParagraphFragmentRecord,
  {
    readonly pageIndex: number;
    readonly offsetX: number;
    readonly offsetY: number;
    readonly placed: PlacedBlockBox;
  }
>();

function pageContribution(
  page: PageRecord,
  index: ControlIndex,
  last: ControlIndex | undefined,
  change: ControlChange | null,
  work?: ContentControlBoundaryWork
): PageGeometryContribution {
  const cached = pageGeometryContributions.get(page);
  if (cached?.version === index.version) return cached.contribution;
  if (cached && change && cached.version === last?.version && !pageShowsAny(page, change.come)) {
    cached.version = index.version;
    return cached.contribution;
  }
  const { blocks: blockIds, paragraphs: paragraphIds } = index.holders;
  const blocks: PlacedBlockBox[] = [];
  const spans: PlacedSpanBox[] = [];
  let lineOrdinal = page.index * PAGE_LINE_ORDINAL_SPAN;
  const lastOrdinal = lineOrdinal + PAGE_LINE_ORDINAL_SPAN - 1;
  // Boxes are stored in the BODY's content-box space, because that is the space the painter
  // and the hit test read them in. A story's fragments are laid out relative to the story's
  // own box, so a story is walked with the offset that carries it into that shared space.
  // Recording a header control's raw box would draw its boundary chrome at the body's origin.
  let offsetX = 0;
  let offsetY = 0;
  const shift = (box: LayoutBox): LayoutBox =>
    offsetX === 0 && offsetY === 0
      ? box
      : { x: box.x + offsetX, y: box.y + offsetY, width: box.width, height: box.height };
  const visit = (pageIndex: number, fragment: BlockFragmentRecord): void => {
    if (fragment.kind === 'paragraph') {
      if (blockIds.has(fragment.paragraphId)) {
        // The other paragraphs of a page that a letter makes anew are the same records.
        const known = placedParagraphs.get(fragment);
        if (
          known?.pageIndex === pageIndex &&
          known.offsetX === offsetX &&
          known.offsetY === offsetY
        )
          blocks.push(known.placed);
        else {
          work && (work.geometryEntries += 1);
          const box = shift(paragraphContentBounds(fragment));
          const placed = {
            pageIndex,
            blockId: fragment.paragraphId,
            box,
            ...paragraphPaintField(fragment, box, offsetX, offsetY),
          };
          placedParagraphs.set(fragment, { pageIndex, offsetX, offsetY, placed });
          blocks.push(placed);
        }
      }
      if (!paragraphIds.has(fragment.paragraphId)) {
        lineOrdinal = Math.min(lineOrdinal + lineCountOf(fragment), lastOrdinal);
        return;
      }
      for (const line of fragment.lines) {
        const lineKey = lineOrdinal;
        // Clamped inside the page's key band: a hostile page with a million zero-height
        // lines must not spill ordinals into the next page's space (the tail lines then
        // share one union box, which degrades gracefully and stays page-local).
        lineOrdinal = Math.min(lineOrdinal + 1, lastOrdinal);
        // The glyph band: the box less the spacing on BOTH sides of it. Subtracting only
        // `leading` was right while every rule put its extra above the text; `auto`/`atLeast`
        // put it below and leave `leading` at zero, which handed a double-spaced line a
        // boundary chip covering the whole doubled box instead of the glyphs in it.
        const textHeight = Math.max(0, line.box.height - line.leading - depthBelowGlyphs(line));
        const lineSpans: PlacedSpanBox[] = [];
        for (const span of line.spans) {
          work && (work.geometryEntries += 1);
          const band: LayoutBox = {
            x: span.box.x + offsetX,
            y: span.box.y + line.leading + offsetY,
            width: span.box.width,
            height: textHeight,
          };
          lineSpans.push({
            pageIndex,
            paragraphId: span.range.paragraphId,
            start: span.range.start,
            end: span.range.end,
            line: lineKey,
            box: band,
            // A fragment that clips to its box shows no ink past it (`clipToBox`).
            ...equationPaintField(
              band,
              fragment.clipToBox ? undefined : span.equation,
              span.box.y + line.baseline + offsetY
            ),
          });
        }
        // An inline drawing occupies one model unit and no span, and it can be a control's
        // whole content (a picture control). Its painted bounds stand in for the span it does
        // not have, merged in offset order so the paragraph's run stays ascending.
        for (const drawing of line.drawings ?? []) {
          work && (work.geometryEntries += 1);
          lineSpans.push({
            pageIndex,
            paragraphId: drawing.paragraphId,
            start: drawing.start,
            end: drawing.start + 1,
            line: lineKey,
            box: shift(drawing.paintBounds),
          });
        }
        if (line.drawings?.length) lineSpans.sort((a, b) => a.start - b.start || a.end - b.end);
        for (const entry of lineSpans) spans.push(entry);
      }
      return;
    }
    if (blockIds.has(fragment.tableId)) {
      work && (work.geometryEntries += 1);
      const box = shift(fragment.box);
      blocks.push({
        pageIndex,
        blockId: fragment.tableId,
        box,
        ...tablePaintField(fragment, box, offsetX, offsetY),
      });
    }
    // Nothing inside is needed: count its lines as the walk below would, one clamp per line.
    const lines = linesOfUnneededTable(fragment, blockIds, paragraphIds);
    if (lines !== null) {
      lineOrdinal = Math.min(lineOrdinal + lines, lastOrdinal);
      return;
    }
    for (const row of fragment.rows) {
      if (row.isHeaderRepeat) continue;
      for (const cell of row.cells) {
        for (const inner of cell.blocks) visit(pageIndex, inner);
      }
    }
  };
  const visitAll = (list: PageRecord['fragments']): void => {
    const known = linesWithoutControl(list, index, last, change);
    if (known !== null) {
      lineOrdinal = Math.min(lineOrdinal + known, lastOrdinal);
      return;
    }
    const [from, found] = [lineOrdinal, blocks.length + spans.length];
    for (const fragment of list) visit(page.index, fragment);
    // A page that is out of line numbers does not tell how many lines the list has.
    if (blocks.length + spans.length === found && lineOrdinal < lastOrdinal)
      withoutControls.set(list, { version: index.version, lines: lineOrdinal - from });
  };
  visitAll(page.fragments);
  for (const story of [page.header, page.footer]) {
    if (!story) continue;
    offsetX = story.box.x - page.contentBox.x;
    offsetY = story.box.y - page.contentBox.y;
    visitAll(story.fragments);
  }
  const contribution: PageGeometryContribution = { blocks, spans };
  pageGeometryContributions.set(page, { version: index.version, contribution });
  return contribution;
}

/** Both pages hold the same blocks and spans at the same places, as after a letter in a line. */
function sameContribution(
  left: PageGeometryContribution,
  right: PageGeometryContribution
): boolean {
  if (left.blocks.length !== right.blocks.length || left.spans.length !== right.spans.length)
    return false;
  for (let at = 0; at < left.blocks.length; at += 1) {
    const [old, now] = [left.blocks[at]!, right.blocks[at]!];
    if (old === now) continue;
    if (old.blockId !== now.blockId || old.pageIndex !== now.pageIndex) return false;
    if (!sameLayoutBox(old.box, now.box) || !sameLayoutBox(old.paintBox, now.paintBox))
      return false;
  }
  for (let at = 0; at < left.spans.length; at += 1) {
    const [old, now] = [left.spans[at]!, right.spans[at]!];
    if (old.paragraphId !== now.paragraphId || old.pageIndex !== now.pageIndex) return false;
    if (old.start !== now.start || old.end !== now.end || old.line !== now.line) return false;
    if (!sameLayoutBox(old.box, now.box) || !sameLayoutBox(old.paintBox, now.paintBox))
      return false;
  }
  return true;
}

/** What stands on each page. Only the pages `anew` are not those of `last` at their place. */
function contributionsOf(
  pages: readonly PageRecord[],
  index: ControlIndex,
  last: Placement | undefined,
  anew: readonly number[],
  change: ControlChange | null,
  work: ContentControlBoundaryWork | undefined
): readonly PageGeometryContribution[] {
  const read = (at: number): PageGeometryContribution =>
    pageContribution(pages[at]!, index, last?.index, change, work);
  if (!last) return pages.map((_, at) => read(at));
  const found = last.pages.slice(0, pages.length);
  const fresh = new Set(anew);
  for (const at of anew) {
    const now = read(at);
    const old = last.pages[at];
    if (old && old !== now && sameContribution(old, now)) {
      pageGeometryContributions.set(pages[at]!, { version: index.version, contribution: old });
      found[at] = old;
    } else found[at] = now;
  }
  if (!change || change.come.size === 0 || fresh.size === pages.length) return found;
  // A new control can stand on blocks that the last layout showed already. The pages of a block
  // follow each other, so a block on a page read above goes on at most beside that page.
  const missing = new Set(change.come);
  const beside: number[] = [];
  for (const at of fresh) {
    const { blocks, spans } = found[at]!;
    for (const { blockId } of blocks) missing.delete(blockId);
    for (const { paragraphId } of spans) missing.delete(paragraphId);
    beside.push(at);
  }
  if (missing.size > 0) {
    for (let at = 0; at < pages.length; at += 1) if (!fresh.has(at)) found[at] = read(at);
    return found;
  }
  for (const from of beside)
    for (const step of [-1, 1])
      for (let at = from + step; at >= 0 && at < pages.length && !fresh.has(at); at += step) {
        if (!pageShowsAny(pages[at]!, change.come)) break;
        fresh.add(at);
        found[at] = read(at);
      }
  return found;
}

function placedGeometryOf(contributions: readonly PageGeometryContribution[]): PlacedGeometryIndex {
  const blocksById = new Map<string, PlacedBlockBox[]>();
  const spansByParagraph = new Map<string, PlacedSpanBox[]>();
  const repeatedParagraphs = new Set<string>();
  for (const contribution of contributions) {
    for (const entry of contribution.blocks) {
      const entries = blocksById.get(entry.blockId);
      if (entries) entries.push(entry);
      else blocksById.set(entry.blockId, [entry]);
    }
    for (const entry of contribution.spans) {
      const entries = spansByParagraph.get(entry.paragraphId);
      if (entries) {
        // Strictly less: equal starts are ordinary within one run (a zero-width span beside a
        // real one), and treating them as a repeat would only cost a linear scan.
        if (entry.start < entries[entries.length - 1]!.start) {
          repeatedParagraphs.add(entry.paragraphId);
        }
        entries.push(entry);
      } else spansByParagraph.set(entry.paragraphId, [entry]);
    }
  }
  return { blocksById, spansByParagraph, repeatedParagraphs };
}

function fragmentsForInlineControl(
  paragraphId: string,
  range: { readonly start: number; readonly end: number },
  geometry: PlacedGeometryIndex,
  work?: ContentControlBoundaryWork
): ContentControlGeometryFragment[] {
  work && (work.paragraphLookups += 1);
  const placed = geometry.spansByParagraph.get(paragraphId) ?? [];
  // Grouped per LINE, not per page: a wrapped control publishes one fragment per line it
  // touches, so chrome never paints a union rectangle over the words beside it.
  // `paints` holds each span's drawn box, which differs from its band only for an equation.
  const byLine = new Map<
    number,
    { pageIndex: number; boxes: LayoutBox[]; paints: LayoutBox[]; painted: boolean }
  >();
  // Paragraph spans are emitted in source-range order. Binary search skips all spans ending
  // before this control, so sibling controls do not repeatedly scan the paragraph prefix.
  //
  // Not for a paragraph the layout draws more than once — see `repeatedParagraphs`. There the
  // array is several ascending runs, both the search and the `break` are wrong, and the only
  // correct thing is to look at every span.
  const repeated = geometry.repeatedParagraphs.has(paragraphId);
  let low = 0;
  let high = placed.length;
  while (!repeated && low < high) {
    work && (work.spanCandidates += 1);
    const middle = low + ((high - low) >> 1);
    const beforeStart =
      range.start === range.end
        ? placed[middle]!.end < range.start
        : placed[middle]!.end <= range.start;
    if (beforeStart) low = middle + 1;
    else high = middle;
  }
  if (repeated) low = 0;
  for (let index = low; index < placed.length; index += 1) {
    const span = placed[index]!;
    work && (work.spanCandidates += 1);
    if (span.end <= range.start) continue;
    if (span.start >= range.end) {
      if (repeated) continue;
      break;
    }
    const group = byLine.get(span.line) ?? {
      pageIndex: span.pageIndex,
      boxes: [],
      paints: [],
      painted: false,
    };
    byLine.set(span.line, group);
    group.boxes.push(span.box);
    group.paints.push(span.paintBox ?? span.box);
    group.painted ||= span.paintBox !== undefined;
  }
  // Empty range (empty control): fall back to a zero-width box at the caret when a span
  // touches the insertion point, otherwise leave fragments empty.
  //
  // One per PAGE the paragraph is drawn on. For a body paragraph that is one box and the loop
  // stops at the first. For a repeated header it is one per page, which is what the outline
  // needs to draw on each of them.
  if (byLine.size === 0 && range.start === range.end) {
    const carets: ContentControlGeometryFragment[] = [];
    const seenPages = new Set<number>();
    for (let index = low; index < placed.length; index += 1) {
      const span = placed[index]!;
      work && (work.spanCandidates += 1);
      if (span.start > range.start) {
        if (repeated) continue;
        break;
      }
      if (range.start > span.end) continue;
      if (seenPages.has(span.pageIndex)) continue;
      seenPages.add(span.pageIndex);
      // A zero-width projected span AT the insertion point is the control's own glyph (a
      // `w:sym` checkbox state owns no model text but paints a box): its painted box is the
      // control's geometry, so the widget can hug the glyph instead of a hairline beside it.
      if (span.start === span.end && span.start === range.start && span.box.width > 0) {
        carets.push({ pageIndex: span.pageIndex, box: span.box });
        if (!repeated) break;
        continue;
      }
      const x =
        span.start === span.end
          ? span.box.x
          : span.box.x +
            (span.box.width * (range.start - span.start)) / Math.max(1, span.end - span.start);
      carets.push({
        pageIndex: span.pageIndex,
        box: { x, y: span.box.y, width: 0, height: span.box.height },
      });
      if (!repeated) break;
    }
    if (carets.length > 0) return carets;
  }
  // Line keys are page-major document order, so sorting by line also sorts by page.
  return [...byLine.entries()]
    .sort(([a], [b]) => a - b)
    .flatMap(([, group]) => {
      const box = unionLayoutBoxes(group.boxes);
      const paintBox = group.painted ? unionLayoutBoxes(group.paints) : null;
      return box ? [{ pageIndex: group.pageIndex, box, ...(paintBox ? { paintBox } : {}) }] : [];
    });
}

/**
 * Wrapper chrome (alias/tag/type/placeholder/binding), memoized per immutable control node:
 * one settle builds a record per control per pass, and re-reading `w:sdtPr` for hundreds of
 * unchanged controls was a measurable share of the boundary attach.
 */
interface ControlChromeMetadata {
  readonly alias?: string;
  readonly tag?: string;
  readonly controlType: ContentControlBoundaryRecord['controlType'];
  readonly placeholder: boolean;
  readonly bound: boolean;
}

const controlChromeMemos = new WeakMap<OoxmlElement, ControlChromeMetadata>();

/** Control types whose binding writes edits back to the store node (`isValueBoundKind`). */
const TWO_WAY_BOUND_TYPES: ReadonlySet<ContentControlBoundaryRecord['controlType']> = new Set([
  'plainText',
  'checkbox',
  'dropdown',
  'comboBox',
  'date',
]);

function controlChromeOf(control: OoxmlElement): ControlChromeMetadata {
  const cached = controlChromeMemos.get(control);
  if (cached !== undefined) return cached;
  const properties = contentControlPropertiesOf(control);
  const alias = propertyVal(properties, 'alias');
  const tag = propertyVal(properties, 'tag');
  const controlType = mapContentControlType(properties);
  const chrome: ControlChromeMetadata = {
    ...(alias !== undefined ? { alias } : {}),
    ...(tag !== undefined ? { tag } : {}),
    controlType,
    placeholder: propertyChild(properties, 'showingPlcHdr') !== undefined,
    // A binding on a value kind is two-way (`dataBinding`, §17.5.2.6), so it locks nothing.
    bound:
      propertyChild(properties, 'dataBinding') !== undefined &&
      !TWO_WAY_BOUND_TYPES.has(controlType),
  };
  controlChromeMemos.set(control, chrome);
  return chrome;
}

function boundaryRecordOf(
  collected: CollectedControl,
  geometry: PlacedGeometryIndex,
  work?: ContentControlBoundaryWork
): ContentControlBoundaryRecord {
  const fragments =
    collected.level === 'inline' && collected.paragraphId && collected.range
      ? fragmentsForInlineControl(collected.paragraphId, collected.range, geometry, work)
      : fragmentsForBlockControl(collected.blockIds, geometry.blocksById, work);
  // A control on one page shares this record with that page, so it names its first fragment.
  return { ...boundaryRecord(collected, fragments), firstFragmentIndex: 0 };
}

interface Placement extends ControlPlacement<PageGeometryContribution> {
  /** The pages that the bounds were read from, before any got a list of controls. */
  readonly given: readonly PageRecord[];
  /** The same pages with their lists. */
  readonly shown: readonly PageRecord[];
  /** The parts that the pages draw. The first one is that of the body. */
  readonly parts: readonly OoxmlPart[];
}

/** The indexes of the pages that `last` did not have at the same place. */
function pagesAnew(pages: readonly PageRecord[], last: Placement | undefined): readonly number[] {
  const anew: number[] = [];
  const [given, shown] = [last?.given ?? [], last?.shown ?? []];
  for (let at = 0; at < pages.length; at += 1)
    if (pages[at] !== given[at] && pages[at] !== shown[at]) anew.push(at);
  return anew;
}

/** The parts of `layout`: those of `last` when its new pages draw the same headers and footers. */
function partsOf(
  layout: SemanticLayout,
  part: OoxmlPart,
  last: Placement | undefined,
  anew: readonly number[]
): readonly OoxmlPart[] {
  const { pages } = layout;
  const same =
    last?.given.length === pages.length &&
    anew.every((at) => {
      const [old, now] = [last.given[at]!, pages[at]!];
      return old.header?.part === now.header?.part && old.footer?.part === now.footer?.part;
    });
  return same ? [part, ...last.parts.slice(1)] : boundaryParts(layout, part);
}

/**
 * The last placement of a story, by its first and its last block: an edit changes one of them
 * at most. A layout holds its own placement, so the one of a closed document is collected.
 */
const lastPlacements = new WeakMap<OoxmlNode, WeakRefOf<Placement>>();
const placementsOf = new WeakMap<readonly ContentControlBoundaryRecord[], Placement>();

function endsOfStory(part: OoxmlPart): readonly OoxmlNode[] {
  const root = storyRootsOf(part)[0]?.root;
  if (!root || root.kind === 'textValue' || root.children.length === 0) return [];
  return [root.children[0]!, root.children[root.children.length - 1]!];
}

function lastPlacementOf(part: OoxmlPart): Placement | undefined {
  for (const block of endsOfStory(part)) {
    const placement = lastPlacements.get(block)?.deref();
    if (placement) return placement;
  }
  return undefined;
}

function rememberPlacement(part: OoxmlPart, placement: Placement, layout: SemanticLayout): void {
  placementsOf.set(placement.contentControls, placement);
  // A layout that is returned as it came keeps its own list, which says the same.
  if (layout.contentControls) placementsOf.set(layout.contentControls, placement);
  const ref = weakRefOf(placement);
  for (const block of endsOfStory(part)) lastPlacements.set(block, ref);
}

/** The record of a control over all its pages. */
export function contentControlRecordOf(
  layout: SemanticLayout,
  id: string
): ContentControlBoundaryRecord | undefined {
  const { contentControls } = layout;
  if (!contentControls) return undefined;
  const index = placementsOf.get(contentControls)?.index;
  // The places go on with the newest index. An earlier layout is searched.
  const place =
    index?.holders.version === index?.version ? index?.holders.places.of(id) : undefined;
  const found = place === undefined ? undefined : contentControls[place];
  return found?.id === id ? found : contentControls.find((record) => record.id === id);
}

function sameBoundaryRecord(
  left: ContentControlBoundaryRecord,
  right: ContentControlBoundaryRecord
): boolean {
  return (
    left.id === right.id &&
    left.alias === right.alias &&
    left.tag === right.tag &&
    left.controlType === right.controlType &&
    left.lock === right.lock &&
    left.effectiveLock === right.effectiveLock &&
    left.placeholder === right.placeholder &&
    left.bound === right.bound &&
    left.nestingDepth === right.nestingDepth &&
    left.level === right.level &&
    left.firstFragmentIndex === right.firstFragmentIndex &&
    sameModelRange(left.range, right.range) &&
    sameGeometryFragments(left.fragments, right.fragments)
  );
}

function sameBoundaryList(
  left: readonly ContentControlBoundaryRecord[] | undefined,
  right: readonly ContentControlBoundaryRecord[]
): boolean {
  if (!left) return right.length === 0;
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index] && !sameBoundaryRecord(left[index]!, right[index]!))
      return false;
  }
  return true;
}

/**
 * The control-carrying wrapper built for one raw page, kept on the page it wraps.
 *
 * Weak on the raw page, so a page that falls out of the layout takes its wrapper with it.
 */
const wrappedPages = new WeakMap<
  PageRecord,
  { readonly controls: readonly ContentControlBoundaryRecord[]; readonly wrapped: PageRecord }
>();

/**
 * Publish content-control boundary records onto a laid-out document.
 *
 * Page fragment identity is preserved when a page's control list is unchanged; metadata-only
 * edits replace the page wrapper so consumers never read a stale `contentControls` array from
 * an identity-reused page. When no page wrapper needs rewriting, the prior `pages` array is
 * kept by reference so a no-change resume still satisfies `layout.pages` identity.
 */

export function attachContentControlBoundaries(
  layout: SemanticLayout,
  part: OoxmlPart,
  token = contentControlContextToken(part),
  work?: ContentControlBoundaryWork
): SemanticLayout {
  // The token the CALLER passes is the body part's. A control in a header lives in a different
  // part, whose token the body's does not move with — so the authority is derived here, over
  // every story part the layout draws. Each part's own token is memoized, so the extra parts
  // cost a join rather than a walk.
  const known = lastPlacementOf(part);
  const anew = pagesAnew(layout.pages, known);
  const parts = partsOf(layout, part, known, anew);
  if (parts.length > 1) {
    const perPart = parts.map((storyPart) => contentControlContextToken(storyPart));
    // EMPTY when no part holds a control, not `'|'`. A join of empty strings is truthy, which
    // defeated the short-circuit below for every document that merely HAS a header — so the
    // common case paid the full collect-and-index walk on every pass.
    token = perPart.some((each) => each !== '') ? perPart.join('|') : '';
  }
  // The token includes every control id, so an empty token proves there are no controls.
  // Avoid both otherwise-unconditional full walks: collecting controls from the tree and
  // indexing every placed fragment/span across every page.
  if (token === '') {
    let pagesHaveControls = false;
    for (const { contentControls: own } of layout.pages) if (own?.length) pagesHaveControls = true;
    if (!pagesHaveControls) return withoutContentControls(layout);
    const pages = layout.pages.map((page) =>
      page.contentControls !== undefined && page.contentControls.length > 0
        ? { ...page, contentControls: [] }
        : page
    );
    return { ...layout, pages, contentControls: [], controlContextToken: token };
  }

  const { index, change } = controlIndexOver(parts, known?.index);
  const contributions = contributionsOf(layout.pages, index, known, anew, change, work);
  const placement = placeControls(index, contributions, known, change, {
    geometryOf: placedGeometryOf,
    recordOf: (control, geometry) => boundaryRecordOf(control, geometry, work),
    same: sameBoundaryRecord,
    ...(work ? { onPage: () => void (work.pageFragments += 1) } : {}),
  });
  const { contentControls } = placement;

  const { given, shown } = withLists(layout.pages, placement, known, anew);
  let samePages = true;
  for (let at = 0; samePages && at < shown.length; at += 1)
    samePages = shown[at] === layout.pages[at];
  const published = known?.shown === shown;
  const pages = samePages && !published ? layout.pages : shown;
  rememberPlacement(part, { ...placement, given, shown: pages, parts }, layout);

  if (
    samePages &&
    layout.controlContextToken === token &&
    sameBoundaryList(layout.contentControls, contentControls)
  )
    return layout;

  return { ...layout, pages, contentControls, controlContextToken: token };
}

/** The pages with their lists of controls. A page that `last` had, with the same list, stays. */
function withLists(
  pages: readonly PageRecord[],
  placement: ControlPlacement<PageGeometryContribution>,
  last: Placement | undefined,
  anew: readonly number[]
): Pick<Placement, 'given' | 'shown'> {
  if (placement === last && anew.length === 0) return last;
  // A page that a layout already published comes back as the page it was made from.
  const given = last?.given.slice(0, pages.length) ?? [];
  for (const at of anew) given[at] = pages[at]!;
  const other = new Set(anew);
  const { byPage } = placement;
  for (let at = 0; at < pages.length; at += 1) if (byPage[at] !== last?.byPage[at]) other.add(at);
  const shown = last?.shown.slice(0, pages.length) ?? [];
  for (const at of other) shown[at] = withControls(pages[at]!, given[at]!, byPage[at] ?? []);
  return { given, shown };
}

/**
 * `page` with the controls on it. `bare` is the page it was made from.
 *
 * Pagination hands a page that it did not touch back without the list, so the page made for it
 * last time is kept: the layout indexes of a page and the sheets of paint go by the page object.
 */
function withControls(
  page: PageRecord,
  bare: PageRecord,
  controls: readonly ContentControlBoundaryRecord[]
): PageRecord {
  if (sameBoundaryList(page.contentControls, controls)) return page;
  const cached = wrappedPages.get(bare);
  if (cached && sameBoundaryList(cached.controls, controls)) return cached.wrapped;
  const wrapped = { ...bare, contentControls: controls };
  const geometry = pageGeometryContributions.get(bare);
  if (geometry) pageGeometryContributions.set(wrapped, geometry);
  wrappedPages.set(bare, { controls, wrapped });
  return wrapped;
}

/**
 * Every content control a part declares, in document order, WITHOUT geometry.
 *
 * For callers that want the ROSTER rather than the rectangles — the Tab walk through form
 * fields is the one, and it needs story order, not boxes. `fragments` comes back empty here
 * by design; a caller that needs geometry reads `layout.contentControls`, which covers every
 * story the layout draws.
 */
export function contentControlRecordsInPart(
  part: OoxmlPart,
  /**
   * Keep only controls holding one of these paragraphs.
   *
   * For a notes PART, which holds every note in the document rather than one story. Rostered
   * whole, Tab walked out of the open footnote and into the next one, and the keystrokes after
   * it landed in a note the reader was not in.
   */
  withinParagraphs?: ReadonlySet<string>
): readonly ContentControlBoundaryRecord[] {
  const controls = collectedControlIndexOf(part).controls.filter((collected) => {
    if (!withinParagraphs) return true;
    if (collected.paragraphId !== undefined) return withinParagraphs.has(collected.paragraphId);
    // Any paragraph the control DRAWS, not just a top-level one. `blockIds` carries table ids
    // as well as paragraph ids, and the membership set is paragraphs alone — so a block control
    // wrapping a table matched nothing and dropped out of the roster entirely.
    return paragraphsUnder(collected.control).some((id) => withinParagraphs.has(id));
  });
  return controls.map((entry) => boundaryRecord(entry));
}

/** Every paragraph id anywhere under a control, tables and nested controls included. */
function paragraphsUnder(control: OoxmlElement): string[] {
  const found: string[] = [];
  const walk = (nodes: readonly OoxmlNode[]): void => {
    for (const node of nodes) {
      if (node.kind === 'textValue') continue;
      if (node.kind === 'paragraph') {
        found.push(node.id);
        continue;
      }
      if (isContentControl(node)) {
        walk(contentControlContentChildren(node));
        continue;
      }
      walk(node.children);
    }
  };
  walk(contentControlContentChildren(control));
  return found;
}

/**
 * The innermost content control holding `paragraphId`, in `part`.
 *
 * Deepest wins, matching the geometry path's innermost-by-nesting rule: a control inside a
 * control is the one the caret is actually in.
 */
export function contentControlHoldingParagraph(
  part: OoxmlPart,
  paragraphId: string
): ContentControlBoundaryRecord | null {
  let found: CollectedControl | null = null;
  for (const collected of collectedControlIndexOf(part).controls) {
    // `blockIds` carries a table's OWN id and stops there, so a paragraph inside a table
    // inside a block control is in no `blockIds` list. `contentControlRecordsInPart` was
    // given `paragraphsUnder` for exactly that; this reader was not, so the caret in such a
    // cell reported no control at all — no outline, `remove()` answering `notFound`, and
    // `navigate` stepping over it. Every scope but the body routes through here.
    const holds =
      collected.paragraphId === paragraphId ||
      collected.blockIds.includes(paragraphId) ||
      paragraphsUnder(collected.control).includes(paragraphId);
    if (!holds) continue;
    if (!found || collected.nestingDepth >= found.nestingDepth) found = collected;
  }
  return found ? boundaryRecord(found) : null;
}

function boundaryRecord(
  collected: CollectedControl,
  fragments: readonly ContentControlGeometryFragment[] = []
): ContentControlBoundaryRecord {
  const chrome = controlChromeOf(collected.control);
  return {
    id: collected.control.id,
    ...(chrome.alias !== undefined ? { alias: chrome.alias } : {}),
    ...(chrome.tag !== undefined ? { tag: chrome.tag } : {}),
    controlType: chrome.controlType,
    lock: collected.lockStack[collected.lockStack.length - 1] ?? 'unlocked',
    effectiveLock: effectiveContentControlLock(collected.lockStack),
    placeholder: chrome.placeholder,
    bound: chrome.bound,
    nestingDepth: collected.nestingDepth,
    level: collected.level,
    fragments,
    ...modelRangeOf(collected),
  };
}
