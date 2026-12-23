// Blank sheets that give a section the page parity it must start on.
//
// Two rules put an empty sheet in front of a section that starts a new page:
//
// - `w:type` `oddPage` / `evenPage` (ECMA-376 §17.18.77) starts the section on the next page
//   whose DISPLAYED number is odd / even. The skipped sheet takes the number in between.
// - Under `w:evenAndOddHeaders` (§17.10.1) a section that restarts its numbering starts on a
//   sheet whose continued number has the parity of the restarted number. A restart on a
//   shared continuous sheet does not reset that sequence. `w:mirrorMargins` (§17.15.1.57)
//   gives the document the same facing pages, so it applies the same rule: the callers pass
//   either setting as `evenAndOddHeaders`.
//
// A restarted number does not move when a sheet is added. With alternating headers enabled,
// an explicit odd/even break selects physical sheet parity before the restart is applied.
// Otherwise the restart selects that parity. Without alternating headers, a restart adds no
// sheet. Continuous sections share the previous sheet and never get one.
//
// The sheet is empty: no body, header, footer, drawing, or page border. It is not a page of
// either section, so SECTIONPAGES does not count it. NUMPAGES counts it like every sheet.

import { verticalMarginInsets } from './page-body-margins.ts';
import type { DocumentSection } from './section-properties.ts';
import type { PageGeometry, PageRecord } from './semantic-records.ts';

export interface ParitySheetInputs {
  readonly breakType: DocumentSection['properties']['breakType'];
  /** `w:pgNumType/@w:start` when the section restarts its numbering. */
  readonly restart: number | undefined;
  /** The continued number before applying this section's restart or adding a blank. */
  readonly nextDisplayed: number;
  /** Continued sheet number, excluding restarts on a shared sheet. */
  readonly nextParity?: number;
  /** The document index of the section's first sheet when nothing is inserted. */
  readonly sheetIndex: number;
  readonly evenAndOddHeaders: boolean;
}

/** Whether the section needs one blank sheet in front of it. */
export function sectionNeedsParitySheet(inputs: ParitySheetInputs): boolean {
  if (inputs.breakType === 'continuous' || inputs.sheetIndex === 0) return false;
  if (inputs.restart !== undefined) {
    // Ordinary restarts continue the preceding sheet sequence. Explicit odd/even breaks
    // select a physical sheet, independently of the displayed number restarted there.
    const parity =
      inputs.breakType === 'oddPage' ? 1 : inputs.breakType === 'evenPage' ? 0 : inputs.restart;
    const explicit = inputs.breakType === 'oddPage' || inputs.breakType === 'evenPage';
    const continued = explicit
      ? inputs.sheetIndex + 1
      : (inputs.nextParity ?? inputs.nextDisplayed);
    return inputs.evenAndOddHeaders && (parity - continued) % 2 !== 0;
  }
  if (inputs.breakType === 'oddPage') return inputs.nextDisplayed % 2 === 0;
  if (inputs.breakType === 'evenPage') return inputs.nextDisplayed % 2 !== 0;
  return false;
}

/**
 * The blank sheet at `index`, `sheetY` down the stack, sized by the section it precedes.
 *
 * `previous` is the sheet the last pass published for the same section. It is returned by
 * identity when nothing about it moved, so paint and the finalized-page restore keep it.
 */
export function paritySheetAt(
  index: number,
  sheetY: number,
  geometry: PageGeometry,
  previous: PageRecord | undefined
): PageRecord {
  const margins = verticalMarginInsets(geometry);
  if (
    previous &&
    previous.index === index &&
    previous.box.y === sheetY &&
    previous.box.width === geometry.width &&
    previous.box.height === geometry.height &&
    previous.contentBox.x === geometry.margin.left &&
    previous.contentBox.y === sheetY + margins.top &&
    previous.contentBox.width === geometry.width - geometry.margin.left - geometry.margin.right &&
    previous.contentBox.height === geometry.height - margins.top - margins.bottom
  ) {
    return previous;
  }
  return {
    id: `page-${index}`,
    index,
    box: { x: 0, y: sheetY, width: geometry.width, height: geometry.height },
    contentBox: {
      x: geometry.margin.left,
      y: sheetY + margins.top,
      width: geometry.width - geometry.margin.left - geometry.margin.right,
      height: geometry.height - margins.top - margins.bottom,
    },
    fragments: [],
    hasBodyPageFields: false,
    parityBlank: true,
  };
}
