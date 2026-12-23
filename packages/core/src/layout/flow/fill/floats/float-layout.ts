// What the floats of a page need of the document: its paragraphs as prepared for breaking, their
// order, and the frame of the sheet that anchors measure from.

import { WML_MAIN_DOCUMENT_PART } from '../../../../store/package/opc-names.ts';
import type { ParagraphLinesContext, PreparedParagraph } from '../../../boxes/paragraph-lines.ts';
import { bodyAnchorFrameBase, type BodyAnchorFrameBase } from '../../../body-flow-helpers.ts';
import type { ExclusionZone } from '../../../drawing-exclusion.ts';
import { paragraphDocumentOrderOf } from '../../../paragraph-document-order.ts';
import { frameOrigins, type ParagraphFrameOrigins } from '../../../paragraph-frame.ts';
import type { ResolvedSectionColumns } from '../../../section-columns.ts';
import type { LayoutBox } from '../../../semantic-records.ts';
import type { PreparedBlock } from '../../../section-prepass-types.ts';
import type { PageFill } from '../../page-entry.ts';
import type { FlowBlock, FlowFacts, PageEnvironment } from '../../page-filler.ts';

export interface FloatLayout {
  readonly context: ParagraphLinesContext;
  /** The place of a block in the story, or -1, and the block at a place. */
  positionOf(block: string): number;
  blockAt(position: number): PreparedBlock | undefined;
  /** The paragraph at a place, prepared for a column of this width. */
  paragraphAt(position: number, width: number): PreparedParagraph | undefined;
  sectionAt(position: number): string;
  /** The order of paragraphs, those in cells included. */
  readonly order: Pick<ReadonlyMap<string, number>, 'get'>;
  /** The columns of a section, from the left edge of the page's text area. */
  columnsOf(section: string): ResolvedSectionColumns;
  /** The width of the text area. */
  readonly contentWidth: number;
  /** The sheet of the page, with the text area ending at `bottom`. */
  frame(bottom: number): BodyAnchorFrameBase;
  /** What frames measure from, for an anchor whose text starts at `text`. */
  frameOrigins(text: LayoutBox, top?: number): ParagraphFrameOrigins;
  /** The paragraph of a frame that stays in the text, prepared for a column. */
  unframedAt(position: number, width: number): PreparedParagraph | undefined;
  /** The space of a block between its neighbours. */
  spaceAt(position: number): FlowBlock['space'];
  /** What stands on the sheet before its text: objects of the header. */
  readonly standing: readonly ExclusionZone[];
  /** What a float has read of the place of the page, so far. */
  readonly read: Pick<PageFill<unknown>, 'sheetParity'>;
  /** A float depends on whether the sheet is odd or even. */
  readParity(): void;
}

/** The story as its floats see it. */
export interface FloatStory {
  readonly context: ParagraphLinesContext;
  positionOf(block: string): number;
  /** The block at a place, prepared for the first column of its section. */
  preparedAt(position: number): PreparedBlock | undefined;
  /** The same paragraph for a column of another width. */
  prepare(position: number, width: number): PreparedParagraph | undefined;
  /** The paragraph of a frame as if it had none. */
  prepareUnframed(position: number, width: number): PreparedParagraph | undefined;
  spaceAt(position: number): FlowBlock['space'];
  sectionAt(position: number): string;
  readonly facts: Pick<FlowFacts, 'section'>;
  /** The block of the story that holds a paragraph of a table cell. */
  hostOf?(paragraph: string): string | undefined;
  /** Objects of the header and footer that text wraps around, on a page of this environment. */
  standingOn?(environment: PageEnvironment): readonly ExclusionZone[];
}

const NONE: readonly ExclusionZone[] = [];

/** Where a paragraph stands among the others: its block, and in a table its place in there. */
function orderIn(story: FloatStory): FloatLayout['order'] {
  const { context } = story;
  return {
    get(id) {
      const own = story.positionOf(id);
      if (own >= 0) return own;
      const host = story.hostOf?.(id);
      const at = host === undefined ? -1 : story.positionOf(host);
      const block = story.preparedAt(at);
      if (block?.kind !== 'table') return undefined;
      const { width } = story.facts.section(story.sectionAt(at)).columns[0]!;
      const within = paragraphDocumentOrderOf(
        [block],
        width,
        context.styleCascade,
        context.displayMode,
        context.authorFilter,
        context.options.compatibilityMode
      );
      const place = within.get(id);
      return place === undefined ? undefined : at + place / (within.size + 1);
    },
  };
}

/** Answers `FlowFacts.floats` for a story: what the floats of one page are placed with. */
export function floatLayouts(story: FloatStory): NonNullable<FlowFacts['floats']> {
  const { context, facts } = story;
  const { options } = context;
  const order = orderIn(story);
  const widthAt = (position: number): number =>
    facts.section(story.sectionAt(position)).columns[0]!.width;

  return (environment, height) => {
    const { geometry, headerBottom, footerTop, sheet = 1 } = environment;
    const { margin } = geometry;
    const contentWidth = geometry.width - margin.left - margin.right;
    const { left: hostLeft } = facts.section(environment.section);
    const columns = new Map<string, ResolvedSectionColumns>();
    const read: { sheetParity?: 0 | 1 } = {};
    const readParity = (): void => {
      read.sheetParity = sheet;
    };
    // Only whether the sheet is odd or even counts, and only for a float that asks.
    const pageNumber = sheet === 0 ? 1 : 2;
    return {
      context,
      positionOf: story.positionOf,
      blockAt: story.preparedAt,
      paragraphAt(position, width) {
        const block = story.preparedAt(position);
        if (block?.kind !== 'paragraph') return undefined;
        return width === widthAt(position) ? block : story.prepare(position, width);
      },
      sectionAt: story.sectionAt,
      order,
      columnsOf(section) {
        let known = columns.get(section);
        if (!known) {
          const { columns: places, left, separator } = facts.section(section);
          const lefts = places.map(({ x }) => x + left - hostLeft);
          const widths = places.map(({ width }) => width);
          known = {
            count: places.length,
            lefts,
            widths,
            gaps: lefts.slice(1).map((next, at) => {
              const own = lefts[at]!;
              return next > own ? next - own - widths[at]! : own - next - widths[at + 1]!;
            }),
            separator,
          };
          columns.set(section, known);
        }
        return known;
      },
      contentWidth,
      frame: (bottom) =>
        bodyAnchorFrameBase({
          pageNumber,
          onPageParityRead: readParity,
          geometry,
          insets: { top: margin.top + headerBottom, bottom: margin.bottom + footerTop, height },
          contentWidth,
          contentHeight: bottom,
          ownerPartName: options.inlineDrawingLayout?.ownerPartName ?? WML_MAIN_DOCUMENT_PART,
          compatibilityMode: options.compatibilityMode,
        }),
      frameOrigins: (text, top) =>
        frameOrigins(pageNumber, geometry, margin.top + headerBottom, text, top),
      unframedAt: story.prepareUnframed,
      spaceAt: story.spaceAt,
      standing: story.standingOn?.(environment) ?? NONE,
      read,
      readParity,
    };
  };
}
