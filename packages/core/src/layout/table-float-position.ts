// Vertical placement for top-level `w:tblpPr` tables.

import { marginInset } from './page-body-margins.ts';

import type { OoxmlElement, OoxmlProperty } from '@docx-editor.dev/core/store';
import type { RevisionAuthorFilter, RevisionDisplayMode } from './revision-projection.ts';
import type { BlockFragmentRecord, TableFragmentRecord } from './semantic-records.ts';
import { readTableStructure, type TableFloatPosition } from './semantic-table.ts';
import type { StyleCascadeTable } from './style-cascade.ts';
import { noteFloatStack } from './table-float-frame.ts';
import { sameTablePosition } from './table-float-stack.ts';

type PositionedTableFragment = TableFragmentRecord & { readonly outOfFlow: true };

type PositionableBlock =
  | { readonly kind: 'table'; readonly table: OoxmlElement }
  | {
      readonly kind: 'paragraph';
      readonly paragraph: OoxmlElement;
      readonly props: readonly OoxmlProperty[];
    };

export interface PositionedTableAnchor {
  readonly table: OoxmlElement;
  readonly sourceIndex: number;
  readonly anchorId: string;
  readonly float: TableFloatPosition;
}

export interface PositionedTableAnchorSignal {
  readonly anchorId: string;
  readonly column: number;
  readonly fragmentIndex: number;
  readonly anchorY: number;
}

const anchorsByParagraphMemo = new WeakMap<
  readonly PositionedTableAnchor[],
  ReadonlyMap<string, readonly PositionedTableAnchor[]>
>();

const sharedAnchorTablesMemo = new WeakMap<readonly PositionedTableAnchor[], ReadonlySet<string>>();

/** True when another positioned table waits for the same anchor as `tableId`. */
export function sharesAnchor(
  positionedTables: readonly PositionedTableAnchor[],
  tableId: string
): boolean {
  let shared = sharedAnchorTablesMemo.get(positionedTables);
  if (!shared) {
    const ids = new Set<string>();
    for (const group of positionedTablesByAnchor(positionedTables).values())
      if (group.length > 1) for (const anchor of group) ids.add(anchor.table.id);
    shared = ids;
    sharedAnchorTablesMemo.set(positionedTables, shared);
  }
  return shared.has(tableId);
}

export function positionedTablesByAnchor(
  positionedTables: readonly PositionedTableAnchor[]
): ReadonlyMap<string, readonly PositionedTableAnchor[]> {
  const memo = anchorsByParagraphMemo.get(positionedTables);
  if (memo) return memo;
  const mutable = new Map<string, PositionedTableAnchor[]>();
  for (const positioned of positionedTables) {
    const entries = mutable.get(positioned.anchorId) ?? [];
    entries.push(positioned);
    mutable.set(positioned.anchorId, entries);
  }
  anchorsByParagraphMemo.set(positionedTables, mutable);
  return mutable;
}

/**
 * The paragraph before `before`. A page-positioned table after a section's mark has no next
 * paragraph in its section (`continuous-section-sheet.ts`); it anchors on the mark instead.
 */
function previousParagraphId(
  blocks: readonly PositionableBlock[],
  before: number
): string | undefined {
  for (let index = before - 1; index >= 0; index -= 1) {
    const block = blocks[index]!;
    if (
      block.kind === 'paragraph' &&
      !block.props.some((property) => property.localName === 'framePr')
    )
      return block.paragraph.id;
  }
  return undefined;
}

/** Resolve each sheet-positioned table to the next regular paragraph in document order. */
export function positionedTableAnchors(
  blocks: readonly PositionableBlock[],
  contentWidth: number,
  styleCascade: StyleCascadeTable | undefined,
  displayMode: RevisionDisplayMode,
  authorFilter: RevisionAuthorFilter | undefined,
  compatibilityMode?: number
): PositionedTableAnchor[] {
  const floatOf = (table: OoxmlElement) =>
    readTableStructure(
      table,
      contentWidth,
      0,
      styleCascade,
      displayMode,
      authorFilter,
      compatibilityMode
    )?.float;
  // Only a table with `w:tblpPr` (CT_TblPPr, ECMA-376 Part 1 §17.4.57) that is not inline needs
  // an anchor. Find one before reading `w:framePr` (CT_FramePr, §17.3.1.11) on each paragraph:
  // a body without one gets no anchors. The floats read here serve the walk below, which reads
  // them in the same state.
  const floats = new Map<number, TableFloatPosition | undefined>();
  let positioned = false;
  for (let sourceIndex = blocks.length - 1; sourceIndex >= 0; sourceIndex -= 1) {
    const block = blocks[sourceIndex]!;
    if (block.kind !== 'table') continue;
    const float = floatOf(block.table);
    floats.set(sourceIndex, float);
    if (float && float.ySpec !== 'inline') {
      positioned = true;
      break;
    }
  }
  if (!positioned) return [];
  const result: PositionedTableAnchor[] = [];
  let nextParagraphId: string | undefined;
  // A text-positioned float follows the next block in flow, an in-flow table included; a
  // page- or margin-positioned one keeps the next paragraph, which prices its earlier text.
  let nextFlowId: string | undefined;
  for (let sourceIndex = blocks.length - 1; sourceIndex >= 0; sourceIndex -= 1) {
    const block = blocks[sourceIndex]!;
    if (
      block.kind === 'paragraph' &&
      !block.props.some((property) => property.localName === 'framePr')
    ) {
      nextParagraphId = block.paragraph.id;
      nextFlowId = block.paragraph.id;
      continue;
    }
    if (block.kind !== 'table') continue;
    const float = floats.has(sourceIndex) ? floats.get(sourceIndex) : floatOf(block.table);
    if (!float || float.ySpec === 'inline') {
      nextFlowId = block.table.id;
      continue;
    }
    const anchorId =
      (float.vertAnchor === 'text' ? nextFlowId : nextParagraphId) ??
      (float.vertAnchor === 'text' ? undefined : previousParagraphId(blocks, sourceIndex));
    result.push({
      table: block.table,
      sourceIndex,
      // Text frames can be all that follows. The end of the section places it then.
      anchorId: anchorId ?? '',
      float,
    });
  }
  result.reverse();
  // A later table of a stack takes the frame indent of the first table
  // (`table-float-frame.ts`). The walk above read each float before it knew the stacks, so
  // each float is read again after its table's record is set. Top first, so a record always
  // names the first table of its stack.
  return result.map((table, index) => {
    const above = result[index - 1];
    const stacks =
      above !== undefined &&
      above.sourceIndex === table.sourceIndex - 1 &&
      above.anchorId === table.anchorId &&
      sameTablePosition(table.table, above.table);
    noteFloatStack(table.table, stacks ? above.table : undefined);
    return { ...table, float: floatOf(table.table) ?? table.float };
  });
}

/** True when a table paints on its anchor sheet without consuming body flow. */
export function isOutOfFlowTableFragment(
  fragment: BlockFragmentRecord
): fragment is PositionedTableFragment {
  return fragment.kind === 'table' && (fragment as PositionedTableFragment).outOfFlow === true;
}

/** One vertical anchor box, in page-content coordinates. */
export interface TableVerticalAnchorFrame {
  readonly top: number;
  readonly height: number;
}

/** The three boxes `w:vertAnchor` can name, resolved for the page being laid out. */
export interface TableVerticalAnchorFrames {
  readonly text: TableVerticalAnchorFrame;
  readonly margin: TableVerticalAnchorFrame;
  readonly page: TableVerticalAnchorFrame;
}

/** The page facts needed to resolve table vertical anchor frames. */
export interface BodyTableVerticalFrameInput {
  readonly pageHeight: number;
  readonly contentInsetTop: number;
  readonly contentHeight: number;
  readonly marginBottom: number;
}

export function bodyTableVerticalAnchorFrames(
  input: BodyTableVerticalFrameInput,
  cursorY: number,
  marginTop: number
): TableVerticalAnchorFrames {
  // `marginTop` is the signed authored value; the margin frame starts at its size.
  const top = marginInset(marginTop);
  return {
    text: { top: cursorY, height: Math.max(0, input.contentHeight - cursorY) },
    margin: {
      top: top - input.contentInsetTop,
      height: Math.max(0, input.pageHeight - top - input.marginBottom),
    },
    page: { top: -input.contentInsetTop, height: input.pageHeight },
  };
}

/**
 * Resolve a floated table's top edge in page-content coordinates.
 *
 * A vertical alignment supersedes `w:tblpY`. `inside` and `outside` use top and bottom until
 * mirrored page margins are modelled. The clamp keeps the leading edge on the sheet.
 *
 * `keepWhole` is set when `w:doNotBreakWrappedTables` (ECMA-376 Part 4, 14.8.3.10) keeps the
 * table in one piece. A table that would then pass the bottom edge of the sheet moves up until
 * its bottom edge meets it, but never above the top edge of the sheet.
 */
export function tableFloatOriginY(
  float: TableFloatPosition,
  tableHeightPt: number,
  frames: TableVerticalAnchorFrames,
  keepWhole = false
): number {
  const frame = frames[float.vertAnchor];
  const slack = frame.height - tableHeightPt;
  let y: number;
  if (float.ySpec === 'center') y = frame.top + slack / 2;
  else if (float.ySpec === 'bottom' || float.ySpec === 'outside') y = frame.top + slack;
  else if (float.ySpec) y = frame.top;
  else y = frame.top + float.yPt;
  if (!Number.isFinite(y)) return frame.top;
  const pageBottom = frames.page.top + frames.page.height;
  if (keepWhole) y = Math.min(y, pageBottom - tableHeightPt);
  return Math.max(frames.page.top, Math.min(y, pageBottom));
}
