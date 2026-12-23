// What the floats of a page need of the document: its paragraphs as prepared for breaking, their
// order, and the frame of the sheet that anchors measure from.

import { WML_MAIN_DOCUMENT_PART } from '../../../../store/package/opc-names.ts';
import type { ParagraphLinesContext, PreparedParagraph } from '../../../boxes/paragraph-lines.ts';
import { bodyAnchorFrameBase, type BodyAnchorFrameBase } from '../../../body-flow-helpers.ts';
import type { ExclusionColumnLayout, ExclusionZone } from '../../../drawing-exclusion.ts';
import { frameOrigins, type ParagraphFrameOrigins } from '../../../paragraph-frame.ts';
import type { ResolvedSectionColumns } from '../../../section-columns.ts';
import { exclusionColumnLayoutOf } from '../../../exclusion-collection-inputs.ts';
import type { TableFlowDeps } from '../../../table-flow-deps.ts';
import type { TableFrames } from '../../../boxes/table-run.ts';
import {
  bodyTableVerticalAnchorFrames,
  type PositionedTableAnchor,
} from '../../../table-float-position.ts';
import type { LayoutBox } from '../../../semantic-records.ts';
import type { PreparedBlock } from '../../../section-prepass-types.ts';
import type { PageFill } from '../../page-entry.ts';
import type { FlowBlock, FlowFacts, PageEnvironment } from '../../page-filler.ts';

/** The positioned tables of one section, by their places in the story. */
export interface PositionedTables {
  readonly anchors: readonly PositionedTableAnchor[];
  /** Whether a table that measures from the page may break (`anchorBreakPolicy`). */
  readonly breaks: ReadonlyMap<string, boolean>;
}

export interface FloatLayout {
  readonly context: ParagraphLinesContext;
  /** The place of a block in the story, or -1, and the block at a place. */
  positionOf(block: string): number;
  blockAt(position: number): PreparedBlock | undefined;
  /** The paragraph at a place, prepared for a column of this width. */
  paragraphAt(position: number, width: number): PreparedParagraph | undefined;
  sectionAt(position: number): string;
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
  boxAt(position: number): FlowBlock['box'] | undefined;
  /** The positioned tables of the section that holds a place, and their inputs. */
  positionedTables(position: number): PositionedTables;
  tableDeps(position: number): TableFlowDeps;
  /** What a positioned table measures from, for an anchor at `y` in a column. */
  tableFrames(column: Pick<LayoutBox, 'x' | 'width'>, y: number): TableFrames;
  /** The columns of a section as zones are made with. */
  exclusionColumns(section: string): ExclusionColumnLayout;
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
  boxAt(position: number): FlowBlock['box'] | undefined;
  positionedTables(position: number): PositionedTables;
  tableDeps(position: number): TableFlowDeps;
  sectionAt(position: number): string;
  readonly facts: Pick<FlowFacts, 'section'>;
  /** Objects of the header and footer that text wraps around, on a page of this environment. */
  standingOn?(environment: PageEnvironment): readonly ExclusionZone[];
}

const NONE: readonly ExclusionZone[] = [];

/** Answers `FlowFacts.floats` for a story: what the floats of one page are placed with. */
export function floatLayouts(story: FloatStory): NonNullable<FlowFacts['floats']> {
  const { context, facts } = story;
  const { options } = context;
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
    const layout: FloatLayout = {
      context,
      positionOf: story.positionOf,
      blockAt: story.preparedAt,
      paragraphAt(position, width) {
        const block = story.preparedAt(position);
        if (block?.kind !== 'paragraph') return undefined;
        return width === widthAt(position) ? block : story.prepare(position, width);
      },
      sectionAt: story.sectionAt,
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
      boxAt: story.boxAt,
      positionedTables: story.positionedTables,
      tableDeps: story.tableDeps,
      tableFrames: ({ x, width }, y) => ({
        frames: {
          text: { left: x, width },
          margin: { left: 0, width: contentWidth },
          page: { left: -margin.left, width: geometry.width },
        },
        verticalFrames: bodyTableVerticalAnchorFrames(layout.frame(height), y, margin.top),
      }),
      exclusionColumns: (section) =>
        exclusionColumnLayoutOf(layout.columnsOf(section), contentWidth),
      standing: story.standingOn?.(environment) ?? NONE,
      read,
      readParity,
    };
    return layout;
  };
}
