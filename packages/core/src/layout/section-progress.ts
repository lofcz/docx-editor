import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { finalizePageFieldProjection, withPageFieldSources } from './field-projection.ts';
import { remapPage } from './hf-layout.ts';
import type { LayoutSession, SectionStackSpan } from './layout-session.ts';
import type { LayoutSteps } from './layout-steps.ts';
import type { SectionLayoutResult } from './multi-section-layout.ts';
import type { PageFurniture } from './page-furniture-insets.ts';
import type { PageRecord } from './semantic-records.ts';
import type { BlockLayoutOptions, SemanticLayoutOptions } from './semantic-layout-options.ts';
import { SHEET_GUTTER_PT } from './section-page-furniture.ts';

// Stable per-section slice arrays: reusing the same slice reference for unchanged sections
// lets downstream WeakMap caches (`hasParagraphFrames`, `hasFloatingTables`, exclusion zones)
// hit in O(1) across every untouched section on a keystroke.
const sectionSliceMemos = new WeakMap<LayoutSession, readonly OoxmlElement[]>();

interface SectionFastReuseRecord {
  readonly slice: readonly OoxmlElement[];
  readonly sectionKey: string;
  readonly furniture: PageFurniture | undefined;
  readonly startIndex: number;
  readonly furniturePageNumberStart: number;
  readonly lineCounterStart: number;
  readonly spaceBeforeCarry: number;
  readonly balanceColumns: boolean;
  readonly endsContinuous: boolean;
  readonly markJoinsBreakSheet: boolean;
  readonly paragraphLineUnitPt: number | undefined;
  readonly bodyPageNumberFormat: string | undefined;
  readonly reservesSlice: readonly number[] | null;
  readonly options: SemanticLayoutOptions;
  readonly result: SectionLayoutResult;
}

const sectionFastReuseMemos = new WeakMap<LayoutSession, SectionFastReuseRecord>();

function extractSectionReserves(
  reserves: ReadonlyMap<number, number> | undefined,
  startIndex: number,
  pageCount: number
): readonly number[] | null {
  if (!reserves || reserves.size === 0) return null;
  let result: number[] | null = null;
  for (let offset = 0; offset < pageCount; offset += 1) {
    const height = reserves.get(startIndex + offset);
    if (height !== undefined && height > 0) {
      if (!result) result = [];
      result.push(offset, height);
    }
  }
  return result;
}

function sameSectionReserves(
  previous: readonly number[] | null,
  reserves: ReadonlyMap<number, number> | undefined,
  startIndex: number,
  pageCount: number
): boolean {
  if (!reserves || reserves.size === 0) return previous === null;
  let matchIndex = 0;
  for (let offset = 0; offset < pageCount; offset += 1) {
    const height = reserves.get(startIndex + offset);
    if (height !== undefined && height > 0) {
      if (!previous || previous[matchIndex] !== offset || previous[matchIndex + 1] !== height) {
        return false;
      }
      matchIndex += 2;
    }
  }
  return previous === null ? matchIndex === 0 : matchIndex === previous.length;
}

function sameSectionLayoutOptions(a: SemanticLayoutOptions, b: SemanticLayoutOptions): boolean {
  const aRef = (a as BlockLayoutOptions).refFields;
  const bRef = (b as BlockLayoutOptions).refFields;
  return (
    a.measurer === b.measurer &&
    a.producer === b.producer &&
    a.styleCascade === b.styleCascade &&
    a.numberingIndex === b.numberingIndex &&
    a.listItems === b.listItems &&
    a.defaultTabStopPt === b.defaultTabStopPt &&
    a.compatibilityMode === b.compatibilityMode &&
    a.displayMode === b.displayMode &&
    a.revisionAuthorFilter?.cacheKey === b.revisionAuthorFilter?.cacheKey &&
    a.showFieldCodes === b.showFieldCodes &&
    a.fieldResults === b.fieldResults &&
    a.fieldDate === b.fieldDate &&
    a.fieldCodeRanges === b.fieldCodeRanges &&
    a.tocLinkStyleRanges === b.tocLinkStyleRanges &&
    a.documentProperties === b.documentProperties &&
    a.noteMarks === b.noteMarks &&
    a.drawingLayoutEpoch === b.drawingLayoutEpoch &&
    a.projectionEpoch === b.projectionEpoch &&
    a.drawingLayoutToken === b.drawingLayoutToken &&
    a.drawingSourceOrder === b.drawingSourceOrder &&
    a.blockReservations === b.blockReservations &&
    a.contentControlCollapse === b.contentControlCollapse &&
    a.tocFieldChromeParagraphIds === b.tocFieldChromeParagraphIds &&
    a.emptyTocPlaceholderParagraphIds === b.emptyTocPlaceholderParagraphIds &&
    a.emptyTocSuppressedResultParagraphIds === b.emptyTocSuppressedResultParagraphIds &&
    (aRef === bRef || (aRef !== undefined && bRef !== undefined && aRef.valuesToken === bRef.valuesToken)) &&
    a.pageBottomReservesFollowFlow === b.pageBottomReservesFollowFlow &&
    a.bodyBlockLimit === b.bodyBlockLimit &&
    a.noteRoundBlockLimit === b.noteRoundBlockLimit &&
    a.drawingExclusionPass === b.drawingExclusionPass &&
    a.drawingExclusionConverged === b.drawingExclusionConverged &&
    a.drawingExclusionZonesByPage === b.drawingExclusionZonesByPage
  );
}

export interface FastSectionReuseInput {
  readonly sectionSession: LayoutSession | undefined;
  readonly prevSpan: SectionStackSpan | undefined;
  readonly slice: readonly OoxmlElement[];
  readonly sectionKey: string | undefined;
  readonly furniture: PageFurniture | undefined;
  readonly startIndex: number;
  readonly furniturePageNumberStart: number;
  readonly lineCounterStart: number;
  readonly spaceBeforeCarry: number;
  readonly balanceColumns: boolean;
  readonly endsContinuous: boolean;
  readonly markJoinsBreakSheet: boolean;
  readonly paragraphLineUnitPt: number | undefined;
  readonly bodyPageNumberFormat: string | undefined;
  readonly activeReserves: ReadonlyMap<number, number> | undefined;
  readonly options: SemanticLayoutOptions;
}

/**
 * O(1) reuse for an untouched non-continuous section in a multi-section document.
 *
 * When a section's block slice, geometry/structure key, furniture, flow carry-ins, per-section
 * bottom reserves, and layout options are all identical to the previous pass, skipping the
 * section generator avoids running column/exclusion/prepass setup across dozens of unchanged
 * sections on every keystroke.
 */
export function tryFastReuseSection(input: FastSectionReuseInput): SectionLayoutResult | null {
  const { sectionSession, prevSpan } = input;
  if (!sectionSession || !prevSpan || prevSpan.sourcePages.length === 0) return null;
  if (input.sectionKey === undefined) return null;
  if (input.options.drawingLayoutEpoch === undefined || input.options.projectionEpoch === undefined) {
    return null;
  }
  const previous = sectionFastReuseMemos.get(sectionSession);
  if (!previous) return null;
  if (
    sectionSession.previous === null ||
    sectionSession.previous.pages.length !== prevSpan.sourcePages.length ||
    sectionSession.previous.pages[0] !== prevSpan.sourcePages[0]
  ) {
    return null;
  }
  if (
    previous.slice !== input.slice ||
    previous.sectionKey !== input.sectionKey ||
    previous.furniture !== input.furniture ||
    previous.furniturePageNumberStart !== input.furniturePageNumberStart ||
    previous.lineCounterStart !== input.lineCounterStart ||
    previous.spaceBeforeCarry !== input.spaceBeforeCarry ||
    previous.balanceColumns !== input.balanceColumns ||
    previous.endsContinuous !== input.endsContinuous ||
    previous.markJoinsBreakSheet !== input.markJoinsBreakSheet ||
    previous.paragraphLineUnitPt !== input.paragraphLineUnitPt ||
    previous.bodyPageNumberFormat !== input.bodyPageNumberFormat
  ) {
    return null;
  }
  if (sectionSession.parityDependent && sectionSession.startPageParity !== (input.startIndex & 1)) {
    return null;
  }
  if (!sameSectionLayoutOptions(previous.options, input.options)) return null;
  if (
    !sameSectionReserves(
      previous.reservesSlice,
      input.activeReserves,
      input.startIndex,
      prevSpan.sourcePages.length
    )
  ) {
    return null;
  }
  sectionSession.startPageParity = input.startIndex & 1;
  sectionSession.stats = {
    placed: 0,
    total: input.slice.length,
    reusedPages: prevSpan.sourcePages.length,
    fullPasses: sectionSession.stats.fullPasses,
  };
  return previous.result;
}

export function rememberFastReuseSection(
  input: FastSectionReuseInput,
  result: SectionLayoutResult
): void {
  const { sectionSession } = input;
  if (!sectionSession || input.sectionKey === undefined || result.pages.length === 0) return;
  if (input.options.drawingLayoutEpoch === undefined || input.options.projectionEpoch === undefined) {
    return;
  }
  sectionFastReuseMemos.set(sectionSession, {
    slice: input.slice,
    sectionKey: input.sectionKey,
    furniture: input.furniture,
    startIndex: input.startIndex,
    furniturePageNumberStart: input.furniturePageNumberStart,
    lineCounterStart: input.lineCounterStart,
    spaceBeforeCarry: input.spaceBeforeCarry,
    balanceColumns: input.balanceColumns,
    endsContinuous: input.endsContinuous,
    markJoinsBreakSheet: input.markJoinsBreakSheet,
    paragraphLineUnitPt: input.paragraphLineUnitPt,
    bodyPageNumberFormat: input.bodyPageNumberFormat,
    reservesSlice: extractSectionReserves(
      input.activeReserves,
      input.startIndex,
      result.pages.length
    ),
    options: input.options,
    result,
  });
}

export function stableSectionSlice(
  blocks: readonly OoxmlElement[],
  start: number,
  endExclusive: number,
  sectionSession: LayoutSession | undefined
): readonly OoxmlElement[] {
  const length = endExclusive - start;
  const previous = sectionSession ? sectionSliceMemos.get(sectionSession) : undefined;
  if (previous && previous.length === length) {
    let same = true;
    for (let i = 0; i < length; i += 1) {
      if (previous[i] !== blocks[start + i]) {
        same = false;
        break;
      }
    }
    if (same) return previous;
  }
  const slice = blocks.slice(start, endExclusive);
  if (sectionSession) sectionSliceMemos.set(sectionSession, slice);
  return slice;
}

/**
 * Re-report a section pass's completed pages as the document's: the sheets before the section,
 * then the section's pages so far, numbered and stacked as the final publish places them. A
 * host puts a paused pass back with `snapshotLayoutSession`, which covers the section sessions.
 */
export function* sectionProgress(
  steps: LayoutSteps<SectionLayoutResult>,
  before: readonly PageRecord[] | null,
  sheetY: number,
  displayedStart: number,
  format: string | undefined,
  revision: number
): LayoutSteps<SectionLayoutResult> {
  // Each completed page publishes once, here, without the shared publish memo: the final
  // publish knows the section's page count and must find the memo as the last pass left it.
  const published: PageRecord[] = [];
  const sources: PageRecord[] = [];
  let y = sheetY;
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
    const partial = next.value?.pages;
    if (!before || !partial) {
      yield undefined;
      continue;
    }
    let from = 0;
    while (from < sources.length && from < partial.length && sources[from] === partial[from]) {
      from += 1;
    }
    if (from === partial.length && from === sources.length) {
      yield undefined;
      continue;
    }
    published.length = from;
    sources.length = from;
    const last = published[from - 1];
    y = last ? last.box.y + last.box.height + SHEET_GUTTER_PT : sheetY;
    for (let offset = from; offset < partial.length; offset += 1) {
      const page = partial[offset]!;
      const remapped = remapPage(page, before.length + offset, y);
      const sheet = withPageFieldSources(
        [remapped],
        displayedStart + offset,
        partial.length,
        format
      )[0]!;
      published.push(sheet);
      sources.push(page);
      y = sheet.box.y + sheet.box.height + SHEET_GUTTER_PT;
    }
    yield {
      pages: [...before, ...published],
      finalize: (pages) => finalizePageFieldProjection({ revision, pages }),
    };
  }
}

/**
 * One section's seed entries: the reserves of the pages it had in the previous pass, moved to
 * where its pages start now. Also adds them to `moved`, the map the whole pass used.
 */
export function movedSectionSeed(
  seed: ReadonlyMap<number, number>,
  previous: SectionStackSpan,
  startIndex: number,
  pageIndexStart: number,
  moved: Map<number, number>
): ReadonlyMap<number, number> {
  const shift = startIndex - previous.startIndex;
  const previousStart = pageIndexStart - shift;
  const previousEnd = previousStart + previous.sourcePages.length;
  const own = new Map<number, number>();
  for (const [pageIndex, height] of seed) {
    if (pageIndex < previousStart || pageIndex >= previousEnd) continue;
    own.set(pageIndex + shift, height);
    moved.set(pageIndex + shift, height);
  }
  return own;
}
