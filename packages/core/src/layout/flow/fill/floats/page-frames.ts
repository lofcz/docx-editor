// The text frames of the page being filled (`w:framePr`, CT_FramePr, ECMA-376 Part 1, 17.3.1.11),
// drop caps among them.
//
// A frame leaves the text run and waits for the next block that stays in it. That block is its
// anchor: the frame goes on the page and in the column where the anchor starts. A frame whose
// anchor moves on is owed to the next page. How a frame is measured, grouped with its neighbours
// and placed are the rules of `ParagraphFrameFlow`.

import { paragraphFragment } from '../../../boxes/paragraph-fragment.ts';
import { paragraphLinesRequest, type PreparedParagraph } from '../../../boxes/paragraph-lines.ts';
import type { ExclusionZone } from '../../../drawing-exclusion.ts';
import { fillGroupJoins } from '../../../cell-border-groups.ts';
import { breakPreparedParagraph } from '../../../paragraph-break-request.ts';
import { groupOpeningExtentPt } from '../../../paragraph-fragment-borders.ts';
import { ParagraphFrameFlow, type PendingParagraphFrame } from '../../../paragraph-frame-flow.ts';
import { positionedFrameBottom } from '../../../paragraph-frame.ts';
import {
  addParagraphFrameExclusions,
  unplaceableParagraphFrameIds,
} from '../../../paragraph-frame-exclusion.ts';
import type { AnchoredDrawingRecord } from '../../../drawing-layout.ts';
import { collapsingSpaceAfter } from '../../../style-cascade.ts';
import type { ExclusionColumnLayout } from '../../../drawing-exclusion.ts';
import type {
  BlockFragmentRecord,
  LayoutBox,
  LineRecord,
  ParagraphFragmentRecord,
} from '../../../semantic-records.ts';
import type { CarriedFloat } from '../../flow-token.ts';
import type { FlowBlock } from '../../page-filler.ts';
import type { ColumnRegion } from '../page-parts.ts';
import type { FloatLayout } from './float-layout.ts';

/** Where the block that anchors the waiting frames starts. */
export interface FrameAnchor {
  /** The block, or '' where the section ends without one. */
  readonly id: string;
  /** Its first line, before floats push that down, and the top above its space and its rule. */
  readonly y: number;
  readonly top?: number;
  readonly lines: readonly LineRecord[];
  readonly region: ColumnRegion;
}

export type FramePictures = (at: number, frame: ParagraphFragmentRecord, box: LayoutBox) => void;

interface FramesState {
  readonly waiting: ReturnType<ParagraphFrameFlow['checkpoint']>;
  readonly placed: number;
}

const unclipped = <T>(drawing: T): T => drawing;
const NO_CLIP: LayoutBox = { x: 0, y: 0, width: Infinity, height: Infinity };

export class PageFrames {
  private readonly flow: ParagraphFrameFlow;
  private readonly placed: ParagraphFragmentRecord[] = [];
  /** The section of the anchor of each placed frame. */
  private readonly sections: string[] = [];

  constructor(
    private readonly layout: FloatLayout,
    /** The height of the text area. */
    private readonly height: number
  ) {
    this.flow = new ParagraphFrameFlow(layout.context.options.compatibilityMode);
  }

  get waits(): boolean {
    return this.flow.checkpoint() !== undefined;
  }

  get fragments(): readonly ParagraphFragmentRecord[] {
    return this.placed;
  }

  /** Lays the frame's paragraph out from the frame's own corner, and holds it for its anchor. */
  take(
    entry: PreparedParagraph,
    at: number,
    space: FlowBlock['space'],
    listItem: PreparedParagraph['listItem']
  ): void {
    const { layout, flow } = this;
    const { context } = layout;
    const { frame, borders } = entry;
    if (!frame) throw new Error('Not a frame');
    const beside = (place: number) =>
      layout.blockAt(place) && layout.sectionAt(place) === layout.sectionAt(at)
        ? layout.blockAt(place)
        : undefined;
    const [above, below] = [beside(at - 1), beside(at + 1)];
    const { cursorY, previousSpaceAfter, groupId } = flow.start(
      frame,
      above?.kind === 'paragraph' ? above.paragraph.id : undefined
    );
    const after = collapsingSpaceAfter(previousSpaceAfter, context.styleCascade);
    const joins = (first: typeof above, second: typeof above): boolean =>
      first?.kind === 'paragraph' &&
      second?.kind === 'paragraph' &&
      second.borderGroupKey !== '' &&
      first.borderGroupKey === second.borderGroupKey;
    const [continuesAbove, continuesBelow] = [joins(above, entry), joins(entry, below)];
    const lines = breakPreparedParagraph({
      ...paragraphLinesRequest(context, entry),
      cache: undefined,
      cacheKey: null,
    });
    if (lines.length === 0) return;
    const ruleRoom = groupOpeningExtentPt(continuesAbove, borders);
    const fragment = paragraphFragment(
      {
        entry,
        lines,
        from: 0,
        to: lines.length,
        placed: {
          y: cursorY,
          spaceBefore: Math.max(space.before, after) - after,
          ruleRoom,
          opensWith: ruleRoom > 0 ? (continuesAbove ? 'between' : 'top') : null,
        },
        spaceAfter: space.after,
        listItem,
      },
      {
        index: 0,
        continuesAbove,
        continuesBelow,
        fillContinuesAbove: fillGroupJoins(above, entry, continuesAbove),
        fillContinuesBelow: fillGroupJoins(entry, below, continuesBelow),
        columnLeft: 0,
        columnWidth: frame.width,
        bottom: Infinity,
        opensPage: false,
        roomBelow: 0,
        inFrame: true,
        clipDrawing: unclipped,
        pageClip: () => NO_CLIP,
      },
      context
    );
    flow.add(frame, fragment, groupId, at);
  }

  /** The zones around the anchor's lines, with those of the frames that wait for it. */
  zonesAt(
    { id, y, top, region }: Omit<FrameAnchor, 'lines'>,
    zones: readonly ExclusionZone[]
  ): readonly ExclusionZone[] {
    if (!this.waits) return zones;
    return this.placement(region).anchorZones(zones, id, y, top ?? y);
  }

  /** The height that a drop cap needs beside the first lines of its anchor. */
  bandBeside(lines: Parameters<ParagraphFrameFlow['requiredAnchorBand']>[0]): number {
    return this.flow.requiredAnchorBand(lines);
  }

  /** The anchor stands, so the frames that wait for it go on the page. */
  publish({ id, y, top, lines, region }: FrameAnchor, pictures?: FramePictures): void {
    if (this.waits) this.placement(region, pictures).publishParagraphFrames(id, y, lines, top);
  }

  private placement(region: ColumnRegion, pictures: FramePictures = () => undefined) {
    const { x, width, column, bottom, section } = region;
    return this.flow.placement({
      origins: (y, top) =>
        this.layout.frameOrigins({ x, y, width, height: Math.max(0, bottom - y) }, top),
      columnIndex: () => column,
      onPageParityRead: () => this.layout.readParity(),
      anchorPictures: pictures,
      publishFragment: (fragment) => {
        this.placed.push(fragment);
        this.sections.push(section);
      },
    });
  }

  /** `others` with one zone for each frame on the page. */
  withZones(
    others: readonly ExclusionZone[],
    pictures: readonly AnchoredDrawingRecord[],
    columnsOf: (section: string) => ExclusionColumnLayout
  ): readonly ExclusionZone[] {
    let zones = others;
    for (const section of new Set(this.sections)) {
      const fragments = this.placed.filter((_, at) => this.sections[at] === section);
      const page = { fragments, anchoredDrawings: pictures };
      const known = new Map([[0, zones]]);
      zones = addParagraphFrameExclusions([page], known, columnsOf(section)).get(0) ?? zones;
    }
    return zones;
  }

  /** Puts the same paragraphs where they stand with the tables of their frames. */
  replaceFrom(first: number, fragments: readonly BlockFragmentRecord[]): void {
    const own = fragments.flatMap((one) => (one.kind === 'paragraph' ? one : []));
    this.placed.splice(first, own.length, ...own);
  }

  holds(zone: string): boolean {
    return this.placed.some(({ positionedFrame }) => `frame:${positionedFrame!.groupId}` === zone);
  }

  /** Paragraphs of frames that leave their anchor no room on any page. They stay in the text. */
  get refused(): ReadonlySet<string> {
    if (this.placed.length === 0) return new Set();
    const contentBox = { x: 0, y: 0, width: this.layout.contentWidth, height: this.height };
    type Page = Parameters<typeof unplaceableParagraphFrameIds>[0][number];
    return unplaceableParagraphFrameIds([
      { fragments: this.placed, contentBox } as unknown as Page,
    ]);
  }

  /** The same, with the frames that wait for an anchor on a later page, as if it opened that. */
  refusedAhead(region: ColumnRegion): ReadonlySet<string> {
    if (!this.waits) return this.refused;
    const state = this.mark();
    this.publish({ id: 'ahead', y: 0, lines: [], region });
    const refused = this.refused;
    this.reset(state);
    return refused;
  }

  /** A section on the same sheet starts below the drop caps of this one. */
  get capsBottom(): number {
    return positionedFrameBottom(this.placed, this.height);
  }

  /** The frames whose anchor is on a later page, in order. */
  get rest(): readonly CarriedFloat[] {
    const items: PendingParagraphFrame[] = [];
    for (let node = this.flow.checkpoint(); node; node = node.previous) items.unshift(node.item);
    return items.flatMap(({ sourceIndex }) => {
      const block = this.layout.blockAt(sourceIndex);
      if (block?.kind !== 'paragraph') return [];
      return { id: block.paragraph.id, kind: 'frame' as const, moves: 0, anchor: block.paragraph };
    });
  }

  mark(): FramesState {
    return { waiting: this.flow.checkpoint(), placed: this.placed.length };
  }

  reset({ waiting, placed }: FramesState): void {
    this.flow.restore(waiting);
    this.placed.length = placed;
    this.sections.length = placed;
  }
}
