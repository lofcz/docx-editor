// Blank parity sheets decided again, after the notes pass of the old driver inserted sheets.

import { paritySheetAt, sectionNeedsParitySheet } from './page-parity-sheet.ts';
import type { DocumentSection } from './section-properties.ts';
import type { PageGeometry, PageRecord, SemanticLayout } from './semantic-records.ts';

/** Where one section's own sheets begin, and what decides its parity and numbering. */
export interface SectionSheetStart {
  /** Body-pass index of the section's first own sheet, after any blank sheet in front. */
  readonly pageIndex: number;
  readonly breakType: DocumentSection['properties']['breakType'];
  readonly restart: number | undefined;
  /** The body pass's running displayed number before any blank sheet in front. */
  readonly runningBefore: number;
  /** Overflow sheets of a section that began on the preceding section's sheet. */
  readonly continuesPreviousSheet?: boolean;
  readonly geometry: PageGeometry;
}

interface ParityPlan {
  readonly evenAndOddHeaders: boolean;
  readonly starts: ReadonlyMap<number, SectionSheetStart>;
  /** Running number after a body-pass sheet, where it is not the sheet's stamp + 1. */
  readonly runningAfter: ReadonlyMap<number, number>;
}

/**
 * Keyed by the body layout the notes pass receives, like the overflow shell resolver. The
 * notes pass inserts sheets after the parity decision, so it needs these inputs to decide
 * again against the final positions.
 */
const parityPlans = new WeakMap<SemanticLayout, ParityPlan>();

/** Whether the layout alternates header and footer variants on odd and even page numbers. */
export function layoutUsesEvenAndOddHeaders(layout: SemanticLayout): boolean {
  return parityPlans.get(layout)?.evenAndOddHeaders ?? false;
}

/** Whether a section of the layout puts even pages on other side margins than odd pages. */
export function layoutHasPageSides(layout: SemanticLayout): boolean {
  const starts = parityPlans.get(layout)?.starts;
  if (!starts) return false;
  for (const start of starts.values()) if (start.geometry.evenPageMargin) return true;
  return false;
}

export function registerParityPlan(
  layout: SemanticLayout,
  evenAndOddHeaders: boolean,
  starts: readonly SectionSheetStart[],
  runningAfter: ReadonlyMap<number, number>
): void {
  parityPlans.set(layout, {
    evenAndOddHeaders,
    starts: new Map(starts.map((start) => [start.pageIndex, start])),
    runningAfter: new Map(runningAfter),
  });
}

/**
 * Decide the blank parity sheets and the continued page numbers again after the notes pass
 * inserted sheets.
 *
 * Uses the body pass's running displayed number, moved by `shift`: the numbered sheets the
 * notes pass inserted since the last restart, plus blank sheets added, minus blank sheets
 * dropped. A restart, visible or ending on a shared sheet, sets the shift back to zero. So a
 * note sheet moves only the unrestarted numbers after it, and a section's number and blank
 * sheet never depend on a note sheet that comes later. Every blank sheet is dropped and the
 * rule runs again at each section start. Runs while body-pass pages still carry their
 * body-pass index.
 */
export function resettleParitySheets(
  pages: readonly PageRecord[],
  layout: SemanticLayout
): readonly PageRecord[] {
  const plan = parityPlans.get(layout);
  if (!plan) return pages;
  const next: PageRecord[] = [];
  let shift = 0;
  /** The running displayed number the next sheet gets, in final terms. */
  let running = 1;
  let parityRunning = 1;
  const numbered = (page: PageRecord, pageNumber: number): PageRecord => {
    const source = page.pageFieldSource;
    return source && source.pageNumber !== pageNumber
      ? { ...page, pageFieldSource: { ...source, pageNumber } }
      : page;
  };
  for (const page of pages) {
    if (page.parityBlank) continue;
    const stored = page.pageFieldSource?.pageNumber;
    if (page.noteStream !== undefined) {
      // A sheet the notes pass inserted takes the running number and moves what follows.
      next.push(numbered(page, running));
      running += 1;
      parityRunning += 1;
      shift += 1;
      continue;
    }
    if (stored === undefined) {
      next.push(page);
      running += 1;
      parityRunning += 1;
      continue;
    }
    const start = plan.starts.get(page.index);
    if (start) {
      let displayed = start.restart ?? start.runningBefore + shift;
      if (
        sectionNeedsParitySheet({
          breakType: start.breakType,
          restart: start.restart,
          nextDisplayed: start.restart === undefined ? displayed : running,
          nextParity: parityRunning,
          sheetIndex: next.length,
          evenAndOddHeaders: plan.evenAndOddHeaders,
        })
      ) {
        next.push(paritySheetAt(start.pageIndex, 0, start.geometry, undefined));
        if (start.restart === undefined) displayed += 1;
        parityRunning += 1;
      }
      // A restarted section's stamps are already final; an unrestarted one moves with the
      // sheets in front of it. Its stamp is the body pass's running number, blank included.
      shift = start.restart === undefined ? displayed - stored : 0;
    }
    if (
      start &&
      start.restart !== undefined &&
      !(start.continuesPreviousSheet ?? start.breakType === 'continuous')
    ) {
      parityRunning = stored + shift;
    }
    parityRunning += 1;
    next.push(numbered(page, stored + shift));
    const restartedAfter = plan.runningAfter.get(page.index);
    if (restartedAfter !== undefined) {
      // A restart ended on this shared sheet: the running number is absolute from here.
      running = restartedAfter;
      shift = 0;
    } else {
      running = stored + shift + 1;
    }
  }
  return next;
}
