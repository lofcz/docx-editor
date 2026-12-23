// Per-page content-box insets, derived from the header and footer variant THAT page shows.
//
// Layout resolves the variant page by page (`w:titlePg` 17.10.6, `w:evenAndOddHeaders` 17.10.1)
// and sizes that page's content box from the chosen variant's own height. A section-wide worst
// case over every variant is wrong wherever the variants differ: a section that sets
// `w:titlePg` but declares no `w:headerReference w:type="first"` has NO header on its first
// page, so that page's body starts at `w:pgMar/@w:top` — not below the default header's height.
//
// The authored margin is a floor (§17.6.11 `w:pgMar`); the header or footer pushes the body
// past it by its own full height, with no share of the sheet as a limit, even below the sheet
// edge. Where the two edges leave no column, the top wins and the body keeps one point of
// column below it: each page then holds one line, and pagination never flows into a
// zero-height or negative column. Margins that alone pass the sheet height do the same.

import type { HeaderFooterStoryLayout } from './hf-layout.ts';
import type { HeaderFooterStoryRecord, PageBorderFrameRecord } from './semantic-records.ts';
import { headerFooterVariantCanPaint } from '../store/package/hf-references.ts';
import { marginIgnoresFurniture, marginInset } from './page-body-margins.ts';
import {
  furnitureHeightFollowsPage,
  furnitureStoryHeight,
  type CountedPageFurniture,
} from './furniture-page-count.ts';

/** Which header/footer variant a page shows (ECMA-376 §17.10.5). */
export type HeaderFooterVariantName = 'default' | 'first' | 'even';

/**
 * Pre-laid page furniture, supplied by the host (phase 2).
 *
 * Baseline stories are laid out once per variant (`layoutHeaderFooterStory`) for furniture
 * height. Stories that actually contain allowlisted PAGE/NUMPAGES fields attach a projector
 * so document-level finalize can re-layout under the known page count; field-free furniture
 * reuses the baseline on every sheet.
 */
export interface PageFurniture {
  readonly titlePage: boolean;
  readonly evenAndOddHeaders: boolean;
  readonly headers: ReadonlyMap<HeaderFooterVariantName, HeaderFooterStoryLayout>;
  readonly footers: ReadonlyMap<HeaderFooterVariantName, HeaderFooterStoryLayout>;
}

/** Content height, in points, that header or footer growth always leaves the body. */
const MIN_FURNITURE_COLUMN = 1;

/** The content box one page gets, in points, relative to the sheet's top-left. */
export interface PageContentInsets {
  /** Distance from the sheet's top edge to the content box. */
  readonly top: number;
  /** Distance from the content box's bottom edge to the sheet's bottom edge. */
  readonly bottom: number;
  /** `pageHeight - top - bottom`. */
  readonly height: number;
  /**
   * The sheet's left and right page margins. Set only for the host sheet of a continued
   * section, whose own side margins can differ from the sheet's.
   */
  readonly left?: number;
  readonly right?: number;
}

export interface PageContentInsetInputs {
  readonly furniture?: PageFurniture;
  readonly pageHeight: number;
  /** Signed `w:pgMar/@w:top` in points; negative is exact (see `page-body-margins.ts`). */
  readonly marginTop: number;
  /** Signed `w:pgMar/@w:bottom` in points; negative is exact. */
  readonly marginBottom: number;
  /** `w:pgMar/@w:header` in points. */
  readonly headerDistance: number;
  /** `w:pgMar/@w:footer` in points. */
  readonly footerDistance: number;
  /** Where this section's first sheet lands in the document. */
  readonly pageIndexStart: number;
  /** Displayed number of local page zero, before adding later pages. */
  readonly pageNumberStart?: number;
  /**
   * The content box local page 0 must flow against when this section CONTINUES the previous
   * one's sheet, instead of opening one of its own.
   *
   * A `continuous` section's local page 0 is physically the previous section's last sheet: the
   * orchestrator appends the fragments to that page and drops this section's shell, keeping the
   * host's `contentBox`. So the variant this section would resolve for its own first page says
   * nothing about the box the fragments land in — and when both sections carry `w:titlePg`, the
   * host resolves `default` while this section resolves `first`, a taller box, and the flow
   * packs content past the host sheet's content bottom into the bottom margin.
   *
   * Passing the host's own insets makes the shared sheet one box for both flows, whatever
   * either section's variants say.
   */
  readonly continuedPageInsets?: PageContentInsets;
  /** The section-local page that shows the `first` variant; see {@link headerFooterVariantFor}. */
  readonly titlePageIndex?: number;
}

/**
 * The variant the page at section-local `index` shows.
 *
 * `w:titlePg` is a property of the SECTION, so its first page is the section's own first — the
 * local index. Alternating variants use displayed page numbering, including section restarts.
 * The physical document index remains separate for source-addressed header drawings.
 * `titlePageIndex` is 1 for a continued section that puts none of its content on its host
 * sheet: its first own sheet is then its first page.
 */
export function headerFooterVariantFor(
  furniture: PageFurniture | undefined,
  pageNumberStart: number,
  index: number,
  titlePageIndex = 0
): HeaderFooterVariantName {
  if (furniture && headerFooterVariantCanPaint(furniture, 'first') && index === titlePageIndex)
    return 'first';
  if (
    furniture &&
    headerFooterVariantCanPaint(furniture, 'even') &&
    (pageNumberStart + index) % 2 === 0
  ) {
    return 'even';
  }
  return 'default';
}

/**
 * Build the per-page inset resolver for one section pass.
 *
 * Memoized by variant name, of which there are three, so a thousand-page section resolves the
 * arithmetic three times rather than once per sheet.
 */
export function createPageContentInsets(
  inputs: PageContentInsetInputs
): (index: number) => PageContentInsets {
  const { furniture, pageHeight, marginTop, marginBottom } = inputs;
  const memo = new Map<string, PageContentInsets>();
  const pageCount = (furniture as CountedPageFurniture | undefined)?.pageCount;
  const edge = (
    distance: number,
    story: HeaderFooterStoryLayout | undefined,
    margin: number,
    pageNumber: number
  ) =>
    // A negative margin is exact (§17.6.11): the header or footer overlaps the body instead of
    // pushing it. An absent variant reserves nothing: the page has no furniture on that edge
    // at all, so the authored margin is the whole inset.
    marginIgnoresFurniture(margin)
      ? marginInset(margin)
      : Math.max(margin, story ? distance + furnitureStoryHeight(story, pageNumber, pageCount) : 0);
  return (index: number): PageContentInsets => {
    // Local page 0 of a continued section is the host's sheet, not this section's first page.
    if (index === 0 && inputs.continuedPageInsets) return inputs.continuedPageInsets;
    const variant = headerFooterVariantFor(
      furniture,
      inputs.pageNumberStart ?? inputs.pageIndexStart + 1,
      index,
      inputs.titlePageIndex
    );
    const pageNumber = (inputs.pageNumberStart ?? inputs.pageIndexStart + 1) + index;
    // A count-sized story whose PAGE field also moves its height is sized page by page.
    const perPage =
      furnitureHeightFollowsPage(furniture?.footers.get(variant), pageCount) ||
      furnitureHeightFollowsPage(furniture?.headers.get(variant), pageCount);
    const key = perPage ? `${variant}:${index}` : variant;
    const cached = memo.get(key);
    if (cached) return cached;
    const top = edge(inputs.headerDistance, furniture?.headers.get(variant), marginTop, pageNumber);
    const bottom = Math.min(
      edge(inputs.footerDistance, furniture?.footers.get(variant), marginBottom, pageNumber),
      pageHeight - top - MIN_FURNITURE_COLUMN
    );
    const insets: PageContentInsets = Object.freeze({
      top,
      bottom,
      height: pageHeight - top - bottom,
    });
    memo.set(key, insets);
    return insets;
  };
}

/** What a sheet shows around its text: its content box and its furniture. */
export interface SheetShell {
  readonly insets: PageContentInsets;
  /**
   * The content box's left edge from the sheet's left edge, for the number the sheet shows.
   * A section with mirrored side margins or a gutter on facing pages (`w:mirrorMargins`
   * §17.15.1.57, `w:pgMar/@w:gutter` §17.6.11) has two values.
   */
  readonly contentLeft?: number;
  readonly header?: HeaderFooterStoryRecord;
  readonly footer?: HeaderFooterStoryRecord;
  /** The `w:pgBorders` frame of the sheet's own position in its section. */
  readonly pageBorders?: PageBorderFrameRecord;
}
