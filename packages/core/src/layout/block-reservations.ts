// Block reservations: extra flow height a host reserves after one body paragraph or one paragraph
// in a cell, so a rendered widget taller than its native Word fallback pushes the following
// content down. In a cell it counts as content, so the row grows with it.
//
// A LAYOUT INPUT, never a document edit. Nothing here writes the model, enters history,
// crosses collaboration, or reaches a saved file: the surface supplies reservations to live
// passes only. Values are host measurements, so two sessions with different fonts may
// reserve differently while their documents stay identical.
//
// Units are points, the unit body flow positions in. Values are quantized to a quarter
// point so a measurement that wobbles by float noise does not relayout the document.

import type { OoxmlElement, OoxmlNode } from '@docx-editor.dev/core/store';
import type { ResolvedListItem } from './list-resolve.ts';
import type { ParagraphKeeps } from './pagination-keeps.ts';
import { resolveParagraphLayoutInputs, type StyleCascadeTable } from './style-cascade.ts';
import {
  aggregateParagraphTokensForTableBlock,
  createTableRowTokenStore,
} from './table-paragraph-tokens.ts';

/** Upper bound for one reservation: a few pages. Larger answers are host bugs. */
export const MAX_BLOCK_RESERVATION_PT = 4 * 1584;
const QUANTUM = 4;

/** Upper bound for one horizontal inset: a little more than half a Letter page. */
export const MAX_BLOCK_INSET_PT = 324;

/** Layout-only room around one body paragraph or table, in points. */
export interface BlockInset {
  /** Extra indent on the left, in points. */
  readonly left: number;
  /** Extra indent on the right, in points. */
  readonly right: number;
  /** View padding above a paragraph, retained after Word spacing suppression. Tables ignore it. */
  readonly top?: number;
  /** View padding below a paragraph, retained after Word contextual spacing suppression. Tables ignore it. */
  readonly bottom?: number;
}

/** Extra flow height after body paragraphs, keyed by canonical paragraph ID. */
export interface BlockReservations {
  /** Moves whenever any reservation or inset does; joins the section prepass memo. */
  readonly epoch: string;
  /** Points reserved after the paragraph's last line, or 0. */
  extraAfter(paragraphId: string): number;
  /** Whether a widget lies over the paragraph of a cell without a need for more room. */
  coversInCell?(paragraphId: string): boolean;
  /** Extra indents of a body paragraph or an in-flow table, keyed by node ID. */
  insetOf?(nodeId: string): BlockInset | undefined;
  /** Where the paragraph stands in the group one widget covers, or undefined outside a group. */
  groupPlaceOf?(paragraphId: string): 'inner' | 'last' | undefined;
}

/** Internal measurement of a single paragraph's inline widget before it mounts. */
interface InitialBlockBox {
  readonly key: number;
  current(): boolean;
  reserve(width: number, textHeight: number, pageHeight: number): number;
}
let nextInitialBoxKey = 0;
const openingBoxes = new WeakMap<BlockReservations, ReadonlyMap<string, InitialBlockBox>>();

/** Opening metadata belongs to the surface's current reservation snapshot. */
function initialBlockBoxOf(reservations: BlockReservations | undefined, id: string) {
  const box = reservations && openingBoxes.get(reservations)?.get(id);
  return box?.current() ? box : undefined;
}

/** Quarter-point ceiling of a finite positive value; 0 for anything else. */
export function quantizeBlockReservation(points: number): number {
  if (typeof points !== 'number' || !Number.isFinite(points) || points <= 0) return 0;
  return Math.min(MAX_BLOCK_RESERVATION_PT, Math.ceil(points * QUANTUM - 1e-6) / QUANTUM);
}

/** The cache-key fragment for one block: empty when nothing is reserved or inset. */
export function blockReservationToken(
  reservations: BlockReservations | undefined,
  nodeId: string
): string {
  const box = initialBlockBoxOf(reservations, nodeId);
  const extra = reservations?.extraAfter(nodeId) ?? 0;
  const inset = reservations?.insetOf?.(nodeId);
  const place = reservations?.groupPlaceOf?.(nodeId);
  return (
    (place ? `|group:${place}` : '') +
    (box ? `|initial:${box.key}` : '') +
    (extra > 0 ? `|reserve:${extra}` : '') +
    (reservations?.coversInCell?.(nodeId) ? '|covered' : '') +
    (inset ? `|inset:${inset.left},${inset.right},${inset.top ?? 0},${inset.bottom ?? 0}` : '')
  );
}

const rowTokens = createTableRowTokenStore();

/** {@link blockReservationToken} of a block and of the paragraphs in its cells. */
export function reservationTokenOf(
  reservations: BlockReservations | undefined,
  block: OoxmlElement
): string {
  if (!reservations) return '';
  const own = blockReservationToken(reservations, block.id);
  if (block.kind !== 'table') return own;
  const ofParagraph = (paragraph: OoxmlNode): string =>
    paragraph.kind === 'paragraph' ? blockReservationToken(reservations, paragraph.id) : '';
  const reuse = { rows: rowTokens, scope: reservations, epoch: '' };
  return own + aggregateParagraphTokensForTableBlock(block, ofParagraph, reuse);
}

/** Narrowest text column an inset leaves: one inch. A wider inset is ignored. */
const MIN_INSET_COLUMN_PT = 72;

/** The inset when it leaves a usable column of `width` points; otherwise undefined. */
function usableInset(
  reservations: BlockReservations | undefined,
  nodeId: string,
  width: number
): BlockInset | undefined {
  const inset = reservations?.insetOf?.(nodeId);
  return inset &&
    (inset.left || inset.right) &&
    width - inset.left - inset.right >= MIN_INSET_COLUMN_PT
    ? inset
    : undefined;
}

/**
 * A body paragraph's inputs resolved against its inset column, then moved back into the full
 * column: the inset joins the indents, so every placement that reads `indent.left` and
 * `available` (lines, markers, borders, shading, boundaries) lands inside the inset.
 */
export function resolveInsetParagraph(
  reservations: BlockReservations | undefined,
  paragraph: OoxmlElement,
  width: number,
  styleCascade: StyleCascadeTable | undefined,
  listItem: ResolvedListItem | undefined,
  lineUnitPt: number | undefined
): ReturnType<typeof resolveParagraphLayoutInputs> {
  const paragraphId = paragraph.id;
  const resolve = (column: number) =>
    resolveParagraphLayoutInputs(
      paragraph,
      column,
      styleCascade,
      listItem,
      undefined,
      false,
      lineUnitPt
    );
  const room = reservations?.insetOf?.(paragraphId);
  if (!room) return resolve(width);
  const inset = usableInset(reservations, paragraphId, width);
  const inputs = resolve(inset ? width - inset.left - inset.right : width);
  return {
    ...inputs,
    ...(inset
      ? {
          indent: {
            ...inputs.indent,
            left: inputs.indent.left + inset.left,
            right: inputs.indent.right + inset.right,
          },
        }
      : {}),
  };
}

/** The left inset a list marker moves by: the paragraph's text moved by the same room. */
export function insetLeftOf(
  reservations: BlockReservations | undefined,
  paragraphId: string,
  width: number,
  /** A right-to-left marker is placed from the right edge, which the inset already moved. */
  rtl: boolean
): number {
  return rtl ? 0 : (usableInset(reservations, paragraphId, width)?.left ?? 0);
}

/** The column an in-flow table paginates in, narrowed by its inset. Positioned tables pass false. */
export function insetTableColumn(
  layout: false | { readonly blockReservations?: BlockReservations | undefined },
  tableId: string,
  columnWidth: () => number,
  columnLeft: () => number
): { columnWidth: () => number; columnLeft: () => number } {
  const inset = layout ? usableInset(layout.blockReservations, tableId, columnWidth()) : undefined;
  return inset
    ? {
        columnWidth: () => columnWidth() - inset.left - inset.right,
        columnLeft: () => columnLeft() + inset.left,
      }
    : { columnWidth, columnLeft };
}

/** Quarter-point ceiling of a finite positive side inset, capped; 0 for anything else. */
function quantizeInset(points: number): number {
  return Math.min(MAX_BLOCK_INSET_PT, quantizeBlockReservation(points));
}

/** Points reserved after one paragraph, or 0. */
export function reservedAfterOf(
  reservations: BlockReservations | undefined,
  paragraphId: string
): number {
  return reservations?.extraAfter(paragraphId) ?? 0;
}

/** What the widget over a paragraph in a cell asks of its page. */
interface CellWidgetRoom {
  /** The room below the last line and the space after it, as far as the page has it. */
  readonly after: number;
  /** The paragraph goes to the next page as a whole: a widget is painted once. */
  readonly movesOn: boolean;
}

const NO_WIDGET: CellWidgetRoom = { after: 0, movesOn: false };

/**
 * The widget over a paragraph in a cell, whose placed lines end at `bottom`. What does not fit goes
 * on with its paragraph, as in the text. A page that the paragraph `opens` keeps it, and cuts the
 * widget at its bottom. The hidden text can be as high as the widget: then nothing is reserved, and
 * the lines stay together all the same, unless no page holds them.
 */
export function cellWidgetRoom(
  reservations: BlockReservations | undefined,
  entry: Parameters<typeof paragraphReservation>[1],
  lines: readonly { readonly height: number }[],
  at: {
    readonly bottom: number;
    readonly pageBottom: number;
    readonly complete: boolean;
    readonly opens: boolean;
  }
): CellWidgetRoom {
  const { bottom, pageBottom, complete, opens } = at;
  const after = paragraphReservation(reservations, entry, lines, () => pageBottom);
  if (after <= 0) {
    const id = entry.paragraph.id;
    const covered = reservations?.coversInCell?.(id) || initialBlockBoxOf(reservations, id);
    if (
      !covered ||
      complete ||
      opens ||
      lines.reduce((sum, line) => sum + line.height, 0) > pageBottom
    )
      return NO_WIDGET;
    return { after: 0, movesOn: true };
  }
  const left = complete ? Math.max(0, pageBottom - bottom) : 0;
  return { after: Math.min(after, left), movesOn: !opens && after > left + 0.001 };
}

/** Opening widgets share the line break and column width from this paragraph layout. */
export function paragraphReservation(
  reservations: BlockReservations | undefined,
  entry: { readonly paragraph: { readonly id: string }; readonly available: number },
  lines: readonly { readonly height: number }[],
  pageHeight: () => number
): number {
  const id = entry.paragraph.id;
  const box = initialBlockBoxOf(reservations, id);
  return box
    ? box.reserve(
        entry.available,
        lines.reduce((sum, line) => sum + line.height, 0),
        pageHeight()
      )
    : reservedAfterOf(reservations, id);
}

/**
 * The keeps of a paragraph in the live view. The paragraphs one widget covers stay on one page,
 * as `w:keepLines` and `w:keepNext` (CT_OnOff, ECMA-376 Part 1 §17.3.1.14 and §17.3.1.15) would
 * hold them: the widget is painted once, and a paragraph left behind would show its own text.
 */
export function groupedKeeps(
  reservations: BlockReservations | undefined,
  paragraphId: string,
  keeps: ParagraphKeeps
): ParagraphKeeps {
  const place = reservations?.groupPlaceOf?.(paragraphId);
  return place
    ? { ...keeps, keepLines: true, keepNext: place === 'inner' || keeps.keepNext }
    : keeps;
}

/** Host room around one placed paragraph, in points. */
export interface ParagraphRoom {
  readonly top: number;
  readonly bottom: number;
  /** The widget's own height after the last line. */
  readonly after: number;
}

/**
 * Host chrome owns this view padding. Word can suppress authored spacing, but cannot remove
 * room reserved for a disclosure header or the surrounding container frame. A collapsed mark
 * has no room, and a framed paragraph has no padding.
 */
export function paragraphRoom(
  { blockReservations: reservations }: { readonly blockReservations?: BlockReservations },
  entry: Parameters<typeof paragraphReservation>[1] & { readonly frame?: unknown },
  lines: Parameters<typeof paragraphReservation>[2],
  pageHeight: () => number,
  collapsedMark: boolean
): ParagraphRoom {
  if (!reservations || collapsedMark) return { top: 0, bottom: 0, after: 0 };
  const inset = entry.frame ? undefined : reservations.insetOf?.(entry.paragraph.id);
  return {
    top: inset?.top ?? 0,
    bottom: inset?.bottom ?? 0,
    after: paragraphReservation(reservations, entry, lines, pageHeight),
  };
}

/**
 * The bottom padding that the last line of a paragraph keeps on its page. The paragraph can
 * split before that line, with `w:widowControl` and `w:keepLines` (CT_OnOff). A widget moves its
 * paragraph whole instead (`neededWithRoom`), and padding that no page can hold clips.
 */
export function closingRoom(
  room: ParagraphRoom,
  lastLine: { readonly height: number } | undefined,
  pageHeight: () => number
): number {
  if (room.bottom <= 0 || room.after > 0) return 0;
  return (lastLine?.height ?? 0) + room.bottom <= pageHeight() ? room.bottom : 0;
}

/**
 * Mutable host-side holder. `set` and `setInsets` each replace their whole map and report
 * whether any value changed; `option` is the frozen view a layout pass reads. An entry of 0 tells
 * of a widget that needs no more room. That matters only to a paragraph that `standsInCell`.
 */
export function createBlockReservationState(
  standsInCell: (paragraphId: string) => boolean = () => false
): {
  setInitialHeights(
    heights: ReadonlyMap<string, (widthPt: number) => number>,
    current: (paragraphId: string) => boolean
  ): void;
  set(next: ReadonlyMap<string, number>, groups?: readonly (readonly string[])[]): boolean;
  setInsets(next: ReadonlyMap<string, BlockInset>): boolean;
  option(): BlockReservations | undefined;
} {
  let values = new Map<string, number>();
  let opening = new Map<string, InitialBlockBox>();
  const predicted = new Map<string, number>();
  let insets = new Map<string, BlockInset>();
  let places = new Map<string, 'inner' | 'last'>();
  let covered: ReadonlySet<string> = new Set();
  let generation = 0;
  let current: BlockReservations | undefined;
  const publish = () => {
    generation += 1;
    const frozen = values,
      frozenInsets = insets,
      frozenPlaces = places,
      frozenCovered = covered,
      boxes = opening;
    const isEmpty = [frozen, frozenInsets, frozenPlaces, frozenCovered, boxes].every(
      ({ size }) => size === 0
    );
    current = isEmpty
      ? undefined
      : Object.freeze({
          epoch: `reserve:${generation}`,
          extraAfter: (paragraphId: string) => frozen.get(paragraphId) ?? 0,
          coversInCell: (paragraphId: string) => frozenCovered.has(paragraphId),
          insetOf: (nodeId: string) => frozenInsets.get(nodeId),
          groupPlaceOf: (paragraphId: string) => frozenPlaces.get(paragraphId),
        });
    if (current && boxes.size) openingBoxes.set(current, boxes);
  };
  return {
    setInitialHeights(heights, currentPackage) {
      opening = new Map();
      predicted.clear();
      for (const [id, heightOf] of heights) {
        opening.set(id, {
          key: ++nextInitialBoxKey,
          current: () => currentPackage(id),
          reserve(width, textHeight, pageHeight) {
            const room = quantizeBlockReservation(
              Math.min(pageHeight, heightOf(width)) - textHeight
            );
            predicted.set(id, room);
            return room;
          },
        });
      }
      publish();
    },
    set(next, groups = []) {
      const nextPlaces = new Map<string, 'inner' | 'last'>();
      for (const group of groups)
        if (group.length > 1)
          group.forEach((id, at) => nextPlaces.set(id, at < group.length - 1 ? 'inner' : 'last'));
      const regrouped =
        nextPlaces.size !== places.size ||
        [...nextPlaces].some(([id, place]) => places.get(id) !== place);
      const normalized = new Map<string, number>();
      const nextCovered = new Set<string>();
      for (const [id, points] of next) {
        if (typeof id !== 'string' || !id) continue;
        const value = quantizeBlockReservation(points);
        if (value > 0) normalized.set(id, value);
        else if (covered.has(id) || standsInCell(id)) nextCovered.add(id);
      }
      const recovered =
        nextCovered.size !== covered.size || [...nextCovered].some((id) => !covered.has(id));
      const measuredOpening = opening.size ? [...next.keys()].filter((id) => opening.has(id)) : [];
      if (
        !regrouped &&
        !recovered &&
        !measuredOpening.length &&
        normalized.size === values.size &&
        [...normalized].every(([id, value]) => values.get(id) === value)
      )
        return false;
      // The measured box takes ownership. Equal geometry leaves the painted pages intact.
      const changed =
        regrouped ||
        recovered ||
        [...values.keys()].some((id) => !normalized.has(id)) ||
        [...normalized].some(([id, height]) => (values.get(id) ?? predicted.get(id)) !== height) ||
        measuredOpening.some((id) => !normalized.has(id) && (predicted.get(id) ?? 0) > 0);
      if (measuredOpening.length) {
        opening = new Map(opening);
        for (const id of measuredOpening) {
          opening.delete(id);
          predicted.delete(id);
        }
      }
      values = normalized;
      places = nextPlaces;
      covered = nextCovered;
      publish();
      return changed;
    },
    setInsets(next) {
      const normalized = new Map<string, BlockInset>();
      for (const [id, inset] of next) {
        const left = quantizeInset(inset?.left),
          right = quantizeInset(inset?.right),
          // Vertical room takes no column width. It has the limit of a widget's height.
          top = quantizeBlockReservation(inset?.top ?? 0),
          bottom = quantizeBlockReservation(inset?.bottom ?? 0);
        if (typeof id === 'string' && id && (left > 0 || right > 0 || top > 0 || bottom > 0))
          normalized.set(
            id,
            Object.freeze({
              left,
              right,
              ...(top > 0 ? { top } : {}),
              ...(bottom > 0 ? { bottom } : {}),
            })
          );
      }
      if (
        normalized.size === insets.size &&
        [...normalized].every(([id, value]) => {
          const old = insets.get(id);
          return (
            old?.left === value.left &&
            old.right === value.right &&
            old.top === value.top &&
            old.bottom === value.bottom
          );
        })
      )
        return false;
      insets = normalized;
      publish();
      return true;
    },
    option: () => current,
  };
}
