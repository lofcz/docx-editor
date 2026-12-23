// Reusing layout across a renumbering edit.
//
// Inserting a list item renumbers every later item of the list. When each new number is as
// wide as the old one ("[0003]" for "[0002]"), nothing a line break or a placement reads has
// moved: the marker occupies the same slot and the first line starts at the same place. Only
// the label differs. Keying those blocks on the marker TEXT made every later item a changed
// block, so a single Enter near the top of a long numbered list laid the rest of the list out
// again.
//
// For the editor's body lists, the layout keys therefore read the marker's measured GEOMETRY
// instead of its text, and the published records get their labels from the current list
// items afterwards. A number whose width moves still changes the key and is laid out again.

import { listItemNumberSource } from './cell-list-marker.ts';
import { carryPageOrder } from './document-order.ts';
import { framedTokenJoin } from './framed-token.ts';
import { rtlListMarkerPieces } from './list-marker-bidi.ts';
import { markerComplexStyle, markerComplexStyleFor } from './list-marker-complex-face.ts';
import { ltrListMarkerPieces } from './list-marker-script.ts';
import { listMarkerExtents, listMarkerWidth } from './list-marker-geometry.ts';
import { measuredFacesRevision } from './measured-face-refresh-port.ts';
import {
  changedMarkerPieces,
  listNumberChangeOf,
  sameListNumberChange,
} from './list-view-number.ts';
import { paragraphIsRtl } from './rtl-paragraph.ts';
import { carryPageLines } from './paragraph-lines.ts';
import { carryPagePlacedIds } from './paragraph-range-rects.ts';
import { carryPageTableContributions } from './table-caret-context.ts';
import type { ResolvedListItem } from './list-resolve.ts';
import type {
  BlockFragmentRecord,
  ListMarkerRecord,
  ParagraphFragmentRecord,
  PageRecord,
  SemanticLayout,
  TextMeasurer,
} from './semantic-records.ts';

/** Each item's `cacheToken` without its marker text; recorded where the token is built. */
const shapeTokens = new WeakMap<ResolvedListItem, string>();

/** Record the parts of `item`'s cache token that are not the marker text. */
export function rememberListItemShape(item: ResolvedListItem, shapeToken: string): void {
  shapeTokens.set(item, shapeToken);
}

/** Give `to`, an item derived from `from` with other marker text, the shape of `from`. */
export function carryListItemShape(from: ResolvedListItem, to: ResolvedListItem): void {
  const shape = shapeTokens.get(from);
  if (shape !== undefined) shapeTokens.set(to, shape);
}

/** The items of a story: what their paragraphs' keys read them from. */
type ListItems = ReadonlyMap<string, ResolvedListItem>;

/** What the markers of a story are measured with. */
interface GeometryInputs {
  readonly measurer: TextMeasurer;
  readonly faces: number;
}
const storyGeometry = new WeakMap<ListItems, GeometryInputs>();

const geometryTokens = new WeakMap<ResolvedListItem, GeometryInputs & { readonly token: string }>();

/**
 * Key the items of `listItems` on their marker geometry under `measurer`.
 *
 * Called once per layout pass, before anything reads {@link listLayoutToken}, so a token
 * always describes the measurer of the pass that reads it. The map is registered and no item is
 * measured here: a pass over the first pages of a long document, and a key in it, measure the
 * markers that they lay out. A picture marker keeps its text token: its slot comes from the
 * image, and nothing here relabels one.
 */
export function registerListGeometry(
  listItems: ListItems | undefined,
  measurer: TextMeasurer | undefined
): void {
  if (!listItems || !measurer) return;
  const faces = measuredFacesRevision();
  const known = storyGeometry.get(listItems);
  if (known?.measurer !== measurer || known.faces !== faces)
    storyGeometry.set(listItems, { measurer, faces });
}

function geometryToken(item: ResolvedListItem, inputs: GeometryInputs): string | undefined {
  if (item.picBullet) return undefined;
  const { measurer, faces } = inputs;
  const known = geometryTokens.get(item);
  if (known?.measurer === measurer && known.faces === faces) return known.token;
  const shape = shapeTokens.get(item);
  if (shape === undefined) return undefined;
  const { ascent, descent } = listMarkerExtents(item, measurer);
  const width = listMarkerWidth(item, measurer);
  const parts = ['geometry', shape, String(width), String(ascent), String(descent)];
  const token = framedTokenJoin(parts);
  geometryTokens.set(item, { measurer, faces, token });
  return token;
}

/**
 * The token layout keys read for `item` of `listItems`: its geometry when the story is
 * registered, else `cacheToken`.
 */
export function listLayoutToken(item: ResolvedListItem, listItems: ListItems | undefined): string {
  const inputs = listItems && storyGeometry.get(listItems);
  return (inputs && geometryToken(item, inputs)) ?? item.cacheToken;
}

/** {@link listLayoutToken} of a paragraph's item, or `''` for a paragraph with none. */
export function listItemToken(
  item: ResolvedListItem | undefined,
  listItems: ListItems | undefined
): string {
  return item ? listLayoutToken(item, listItems) : '';
}

// Table styles (§17.7.6) can set w:lang (CT_Language, ECMA-376 Part 1 §17.3.2.20).
// A w:numFmt (CT_NumFmt, §17.9.17) of ordinal (ST_NumberFormat, §17.18.59) at
// any referenced level can therefore change width in the cell alone.
function hasOrdinalLevel(item: ResolvedListItem): boolean {
  return listItemNumberSource(item)?.levels.some((level) => level?.numFmt === 'ordinal') ?? false;
}

/** Keep the full label in table keys when the story width cannot predict the cell width. */
export function tableListItemToken(paragraphId: string, listItems: ListItems | undefined): string {
  const item = listItems?.get(paragraphId);
  return item && hasOrdinalLevel(item) ? item.cacheToken : listItemToken(item, listItems);
}

/**
 * Whether a paragraph is laid out the same with its items of two versions: at most the number in
 * its marker differs. `inTable`: a cell can write the number in another language.
 */
export function sameListLayout(
  paragraphId: string,
  before: ListItems | undefined,
  after: ListItems | undefined,
  inTable = false
): boolean {
  const [old, now] = [before?.get(paragraphId), after?.get(paragraphId)];
  if (old === now) return true;
  if (!old || !now) return false;
  return inTable
    ? tableListItemToken(paragraphId, before) === tableListItemToken(paragraphId, after)
    : listLayoutToken(old, before) === listLayoutToken(now, after);
}

function relabeledMarker(
  marker: ListMarkerRecord,
  item: ResolvedListItem,
  measurer: TextMeasurer,
  props: ParagraphFragmentRecord['props']
): ListMarkerRecord {
  // tableListItemToken invalidates the cell when the number changes. Keep the
  // localized label and pieces that cellListItem measured for this revision.
  if (marker.style.languageLatin !== item.markerStyle.languageLatin && hasOrdinalLevel(item))
    return marker;
  const rtl = paragraphIsRtl(props);
  const change = listNumberChangeOf(item);
  if (
    marker.picture ||
    (marker.text === item.markerText &&
      marker.ordinal === item.ordinal &&
      sameListNumberChange(marker.change, change))
  ) {
    return marker;
  }
  const { ordinal: _ordinal, pieces: _pieces, change: _change, ...kept } = marker;
  // The mark's revisions ride only on a changed marker.
  const { markRevisions: _markRevisions, ...unchanged } = kept;
  const rest = change ? kept : unchanged;
  // Right-to-left pieces resolve at base level 1. Every other marker can still mix scripts.
  const nextPieces = change
    ? // The marker keeps its face, which a table style can set (17.7.6), so the pieces do too.
      changedMarkerPieces(
        change,
        item,
        marker.box,
        measurer,
        rtl,
        marker.style,
        rtl ? markerComplexStyleFor(item.numFmt, marker.style, props) : undefined
      )
    : rtl
      ? rtlListMarkerPieces(
          item.markerText,
          item.markerStyle,
          marker.box,
          measurer,
          markerComplexStyle(item)
        )
      : ltrListMarkerPieces(item.markerText, item.markerStyle, marker.box, measurer);
  return {
    ...rest,
    text: item.markerText,
    ...(item.ordinal === undefined ? {} : { ordinal: item.ordinal }),
    ...(change ? { change } : {}),
    ...(nextPieces ? { pieces: nextPieces } : {}),
  };
}

/** Lists of blocks without a marker, in cells too. A page that only moves keeps its list. */
const withoutMarkers = new WeakSet<readonly BlockFragmentRecord[]>();

function relabeledBlocks(
  blocks: readonly BlockFragmentRecord[],
  listItems: ReadonlyMap<string, ResolvedListItem>,
  measurer: TextMeasurer
): readonly BlockFragmentRecord[] {
  if (withoutMarkers.has(blocks)) return blocks;
  let hasMarkers = false;
  let next: BlockFragmentRecord[] | null = null;
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index]!;
    let replaced: BlockFragmentRecord = block;
    if (block.kind === 'paragraph') {
      hasMarkers ||= block.marker !== undefined;
      const item = block.marker ? listItems.get(block.paragraphId) : undefined;
      const marker =
        item && block.marker ? relabeledMarker(block.marker, item, measurer, block.props) : null;
      if (marker && marker !== block.marker) replaced = { ...block, marker };
    } else {
      let rows: (typeof block.rows)[number][] | null = null;
      for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex += 1) {
        const row = block.rows[rowIndex]!;
        let cells: (typeof row.cells)[number][] | null = null;
        for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex += 1) {
          const cell = row.cells[cellIndex]!;
          const cellBlocks = relabeledBlocks(cell.blocks, listItems, measurer);
          hasMarkers ||= !withoutMarkers.has(cell.blocks);
          if (cellBlocks === cell.blocks) continue;
          cells ??= [...row.cells];
          cells[cellIndex] = { ...cell, blocks: cellBlocks };
        }
        if (!cells) continue;
        rows ??= [...block.rows];
        rows[rowIndex] = { ...row, cells };
      }
      if (rows) replaced = { ...block, rows };
    }
    if (replaced === block) continue;
    next ??= [...blocks];
    next[index] = replaced;
  }
  if (!hasMarkers) withoutMarkers.add(blocks);
  return next ?? blocks;
}

/**
 * Per list item map, then per page object: the page relabelled against that map. Both keys
 * are weak, so a map a later pass replaced is collected with its items — a page entry that
 * held its map strongly kept one superseded map alive per page.
 */
const relabeledPages = new WeakMap<
  ReadonlyMap<string, ResolvedListItem>,
  WeakMap<PageRecord, PageRecord>
>();

/**
 * `layout` with every body list marker labelled from `listItems`.
 *
 * Returns `layout` itself when no label moved. A page that needs no change keeps its identity,
 * and a page already checked against the same list items is not walked again, so an edit that
 * renumbers nothing costs one lookup per page. Only the first `count` pages are read.
 */
export function relabelListMarkers(
  layout: SemanticLayout,
  listItems: ReadonlyMap<string, ResolvedListItem> | undefined,
  measurer: TextMeasurer | undefined,
  count = layout.pages.length
): SemanticLayout {
  if (!listItems || listItems.size === 0 || !measurer) return layout;
  let checked = relabeledPages.get(listItems);
  if (!checked) relabeledPages.set(listItems, (checked = new WeakMap()));
  let pages: PageRecord[] | null = null;
  const end = Math.min(count, layout.pages.length);
  for (let index = 0; index < end; index += 1) {
    const page = layout.pages[index]!;
    let next = checked.get(page);
    if (next === undefined) {
      const fragments = relabeledBlocks(page.fragments, listItems, measurer);
      next = fragments === page.fragments ? page : { ...page, fragments };
      checked.set(page, next);
      if (next !== page) {
        checked.set(next, next);
        // Lines, boxes, and ids are the same objects. A caret read, an order walk, or a
        // table lookup on the relabelled page reuses what the old page already answered.
        carryPageLines(page, next);
        carryPageOrder(page, next);
        carryPagePlacedIds(page, next);
        carryPageTableContributions(page, next);
      }
    }
    if (next === page) continue;
    pages ??= [...layout.pages];
    pages[index] = next;
  }
  return pages ? { ...layout, pages } : layout;
}
