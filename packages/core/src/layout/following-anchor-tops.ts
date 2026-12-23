// Where the next paragraph's leading pictures land, carried from one reflow pass to the next.
//
// A paragraph's last lines may wrap around the leading picture of the next paragraph
// (`followingAnchor` in `paragraph-drawing-wrap.ts`). That picture is not placed yet when the
// paragraph breaks, so its zone comes from the previous pass, where it sat below the place the
// previous pass gave the paragraph. In a run of such paragraphs each pass settled one more link
// of the chain, so the pass count grew with the document, and every pass lays out all of it.
//
// The picture is placed against the next paragraph's top less the lines its own wrap added to
// this paragraph (`displacement`). That top is this paragraph's top plus the extent of its lines
// broken without the picture (the prediction), plus a gap: what lies between the paragraphs,
// such as a bottom border. The gap does not depend on where the paragraphs are. A pass learns it
// where the previous pass placed the picture on the page of its prediction, and keeps it. A break
// then moves the previous pass's zone, on its page, to its prediction plus the gap, and a chain
// settles in a constant number of passes.
//
// A move never puts a picture where the map of an earlier pass of the reflow put it. Then the
// passes cycle through its places, as when a paragraph's last line wraps the picture only while
// the picture sits high enough, and the ordinary passes find that cycle without any move.
//
// Moves run only where ordinary passes show a chain that settles a link at a time: the drift
// between two successive maps alternates direction and shrinks (`driftSettles`). A line that
// only touches a picture's edge stays clear of it (`WRAP_EDGE_TOUCH_PT`), so rounding never
// decides such a wrap, and a move cannot reach a layout that ordinary passes would not.
//
// At a fixed point every zone already sits there, and no zone moves: the layout is the one the
// previous pass's zones alone give. A pass that did move a zone wrapped it where this pass places
// the picture, not where the zones the reflow compares put it, so it never publishes as stable.

import type { DrawingProjection } from '../store/package/drawing-projection.ts';
import { type ExclusionZone } from './drawing-exclusion.ts';
import { emuToPointsSafe, type AnchoredDrawingRecord } from './drawing-layout.ts';

/** Where a break predicted the next paragraph's top: a page index and a y on that page. */
export interface FollowingPrediction {
  readonly pageIndex: number;
  readonly y: number;
}

/** The zones of one paragraph's pictures on the page the previous pass put them on. */
export interface PlacedFollowingZones {
  readonly pageIndex: number;
  readonly zones: readonly ExclusionZone[];
}

/** The predictions of one reflow, shared by its passes. */
export interface FollowingAnchorTops {
  /** Starts a pass laid out under `zonesByPage`, which moves zones only when `mayMove`. */
  beginPass(
    zonesByPage: ReadonlyMap<number, readonly ExclusionZone[]> | undefined,
    mayMove: boolean
  ): void;
  /**
   * Starts one layout of the bodies within the pass. A pass may lay them out more than once
   * (column balancing, the retry without hidden furniture), and its last layout is its result:
   * each layout drops what an earlier one recorded.
   */
  beginLayout(): void;
  /** The body picture zones of paragraph `paragraphId` in that map, in column `columnIndex`. */
  placed(paragraphId: string, columnIndex: number): PlacedFollowingZones | undefined;
  /**
   * How far `placed` (from {@link placed}) moves for `predicted`, made under `key`, or
   * undefined when it stays: while the gap under `key` is not known, in a pass that does not
   * move zones, when the previous pass predicted the same page and still put the pictures on
   * another one (as when the next paragraph did not fit), and when an earlier map of the reflow
   * put the picture at the place the move would take it to. Learns the gap in every pass, and
   * only learns it without `predicted`.
   */
  shift(
    key: string,
    placed: PlacedFollowingZones,
    predicted: FollowingPrediction | undefined
  ): number | undefined;
  /** Whether this pass may move zones: only then does a break need its prediction early. */
  readonly mayMove: boolean;
  /**
   * Records the prediction of a placed break, and whether the break moved a zone that can
   * narrow one of its lines. A later break of the same paragraph in the pass (on the next page,
   * say) replaces the prediction. It replaces the move only on the same page: the lines a moved
   * zone changed on an earlier page stay there.
   */
  record(key: string, prediction: FollowingPrediction, moved: boolean): void;
  /** Whether some placed break of the pass's last layout moved a zone. */
  readonly moved: boolean;
}

/**
 * Whether `drawing` sits at its authored offset below its paragraph's top, so it moves one for
 * one with that top. A simple position, an unresolvable frame, an alignment, and a place clamped
 * to the content top or bottom (`anchor-content-top.ts`) do not follow it.
 */
export function followsParagraphTop(
  drawing: AnchoredDrawingRecord,
  projection: DrawingProjection
): boolean {
  const vertical = projection.position?.vertical;
  if (
    drawing.verticalFrame !== 'paragraph' ||
    drawing.layoutFallback ||
    projection.anchor?.simplePos ||
    !vertical ||
    vertical.align !== null
  )
    return false;
  const offset = vertical.offsetEmu === null ? 0 : emuToPointsSafe(vertical.offsetEmu);
  return offset !== null && Math.abs(drawing.y - drawing.verticalFrameOrigin - offset) < 0.001;
}
