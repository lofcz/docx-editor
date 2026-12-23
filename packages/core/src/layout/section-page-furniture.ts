// The header, the footer and the content box of the pages of one section.
//
// They have to agree: a page whose content box comes from one variant and whose header comes
// from another paints an empty band exactly a header high. So one factory makes both.

import type { FieldPageContext } from './field-page-furniture.ts';
import { storyNeedsPageFields } from './field-projection.ts';
import type { HeaderFooterLayoutPageContext, HeaderFooterStoryLayout } from './hf-layout.ts';
import {
  headerFooterVariantFor,
  type HeaderFooterVariantName,
  type SheetShell,
  type PageContentInsets,
  type PageFurniture,
} from './page-furniture-insets.ts';
import { pageBorderFrame } from './page-border-frame.ts';
import type { ExclusionZone } from './drawing-exclusion.ts';
import { furnitureDrawingExclusionsForPage } from './furniture-drawing-exclusion.ts';
import { clipFurnitureFragments, furniturePaintLimit } from './furniture-overflow-clip.ts';
import type { SectionPageBorders } from './page-borders.ts';
import { geometryOnPage } from './page-geometry.ts';
import type { HeaderFooterStoryRecord, LayoutBox, PageGeometry } from './semantic-records.ts';

export interface SectionPageFurnitureInputs {
  readonly furniture?: PageFurniture;
  readonly geometry: PageGeometry;
  /** `w:pgMar/@w:header` in points. */
  readonly headerDistance: number;
  /** `w:pgMar/@w:footer` in points. */
  readonly footerDistance: number;
  /** Where this section's first sheet lands in the DOCUMENT. */
  readonly pageIndexStart: number;
  /** Displayed number of local page zero. */
  readonly pageNumberStart?: number;
  /**
   * The displayed number of the sheet that a continued section joins. Local page 0 is that
   * sheet, so it keeps the side of the host number, also when the section restarts numbering
   * (`w:pgNumType/@w:start`, CT_PageNumber, ECMA-376 Part 1, 17.6.12).
   */
  readonly hostPageNumber?: number;
  /** The section-local page that shows the `first` variant (`headerFooterVariantFor`). */
  readonly titlePageIndex?: number;
  /** Content width the stories were laid out at. */
  readonly contentWidth: number;
  /** This section's per-page content insets, by section-local index. */
  readonly insetsFor: (localIndex: number) => PageContentInsets;
  /**
   * What the page fields of the stories show. Without it, those of a document that ends with the
   * page: for a reader of places that no number moves.
   */
  readonly fields?: FieldPageContext;
  /** The section's `w:pgBorders`, for the frame a minted sheet draws. */
  readonly pageBorders?: SectionPageBorders;
}

export interface SectionPageFurniture {
  /** The sheet rectangle for section-local `index`, including the scroll-surface gutter. */
  pageBox(index: number): LayoutBox;
  /** The variant page `index` shows — the same resolution its content box was derived from. */
  variantFor(index: number): HeaderFooterVariantName;
  /** The placed header or footer record for section-local `index` on `box`. */
  furnitureFor(
    kind: 'header' | 'footer',
    index: number,
    box: LayoutBox
  ): HeaderFooterStoryRecord | undefined;
  /** The content box and the borders of page `index`. */
  shellAt(index: number): SheetShell;
  /** The wrap zones the header and footer of section-local page `index` lay over its body. */
  furnitureZonesFor(index: number, omitHidden?: boolean): readonly ExclusionZone[];
}

/** Everything a placed header or footer story reads, and nothing from the pass that placed it. */
interface StoryPlacement {
  readonly kind: 'header' | 'footer';
  readonly variant: HeaderFooterVariantName;
  readonly story: HeaderFooterStoryLayout;
  readonly box: LayoutBox;
  readonly geometry: PageGeometry;
  readonly headerDistance: number;
  readonly footerDistance: number;
  readonly contentWidth: number;
  readonly insets: PageContentInsets;
  /** The height the story may paint, when the page's furniture is too tall to show whole. */
  readonly paintLimit?: number;
  /** Set on a page whose side margins are not the section's odd-page margins. */
  readonly onEvenSide?: true;
}

function placeStory(at: StoryPlacement, laid: HeaderFooterStoryLayout): HeaderFooterStoryRecord {
  const { kind, box, geometry } = at;
  const shown =
    at.paintLimit !== undefined && laid.flowHeight > at.paintLimit
      ? clipFurnitureFragments(laid.fragments, at.paintLimit)
      : { fragments: laid.fragments, height: laid.flowHeight };
  const storyY =
    kind === 'header'
      ? box.y + at.headerDistance
      : box.y + geometry.height - at.footerDistance - shown.height;
  return {
    kind,
    variant: at.variant,
    partName: laid.partName,
    ...(laid.part ? { part: laid.part } : {}),
    ...(laid.rId ? { rId: laid.rId } : {}),
    box: {
      x: box.x + geometry.margin.left,
      y: storyY,
      width: at.contentWidth,
      height: shown.height,
    },
    fragments: shown.fragments,
    ...(laid.anchoredDrawings ? { anchoredDrawings: laid.anchoredDrawings } : {}),
  };
}

function layoutStoryForPage(at: StoryPlacement, fields: FieldPageContext): HeaderFooterStoryLayout {
  const { story, geometry } = at;
  let laid = story;
  for (let pass = 0; pass < 8; pass += 1) {
    const storyTop =
      at.kind === 'header'
        ? at.headerDistance
        : geometry.height - at.footerDistance - laid.flowHeight;
    const context: HeaderFooterLayoutPageContext = {
      ...fields,
      contentInsetTop: at.insets.top,
      contentInsetBottom: at.insets.bottom,
      storyTop,
      ...(at.onEvenSide
        ? { marginLeft: geometry.margin.left, marginRight: geometry.margin.right }
        : {}),
    };
    const next = story.withPageContext(context);
    if (Math.abs(next.flowHeight - laid.flowHeight) <= 0.001) return next;
    laid = next;
  }
  throw new Error('header/footer attached-page anchor layout did not converge');
}

/** 24pt gutter between sheets, for the scroll surface. */
export const SHEET_GUTTER_PT = 24;

export function createSectionPageFurniture(
  inputs: SectionPageFurnitureInputs
): SectionPageFurniture {
  const { furniture, geometry, headerDistance, footerDistance, pageIndexStart } = inputs;

  const pageBox = (index: number): LayoutBox => ({
    x: 0,
    y: index * (geometry.height + SHEET_GUTTER_PT),
    width: geometry.width,
    height: geometry.height,
  });

  const firstPageNumber = inputs.pageNumberStart ?? pageIndexStart + 1;
  /**
   * The geometry of section-local page `index`. Its side margins follow the displayed number
   * (`PageGeometry.evenPageMargin`), so the content box, the header, the footer and the page
   * borders of one page all take the same side.
   */
  const geometryAt = (index: number): PageGeometry =>
    geometryOnPage(
      geometry,
      (index === 0 ? inputs.hostPageNumber : undefined) ?? firstPageNumber + index
    );

  const variantFor = (index: number): HeaderFooterVariantName =>
    headerFooterVariantFor(furniture, firstPageNumber, index, inputs.titlePageIndex);

  const furnitureFor = (
    kind: 'header' | 'footer',
    index: number,
    box: LayoutBox
  ): HeaderFooterStoryRecord | undefined => {
    if (!furniture) return undefined;
    const variant = variantFor(index);
    const header = furniture.headers.get(variant);
    const footer = furniture.footers.get(variant);
    const story = kind === 'header' ? header : footer;
    // An absent variant shows nothing: the page falls back to blank, not to `default`.
    if (!story) return undefined;
    const paintLimit = furniturePaintLimit(
      geometry.height,
      header?.flowHeight ?? 0,
      footer?.flowHeight ?? 0
    );
    const pageNumber = firstPageNumber + index;
    const pageContext: FieldPageContext = inputs.fields ?? {
      pageNumber,
      pageCount: pageNumber,
      sectionPageCount: index + 1,
      sheetNumber: pageIndexStart + index + 1,
    };
    const placement: StoryPlacement = {
      kind,
      variant,
      story,
      box,
      geometry: geometryAt(index),
      headerDistance,
      footerDistance,
      contentWidth: inputs.contentWidth,
      insets: inputs.insetsFor(index),
      ...(paintLimit !== undefined ? { paintLimit } : {}),
      ...(geometryAt(index) !== geometry ? { onEvenSide: true as const } : {}),
    };
    const needs = story.pageFieldNeeds;
    // A per-page layout gets the page's side margins (`onEvenSide`), so a drawing, a text
    // frame or a floating table positioned from the page edge stays there on an even page.
    const needsPerPageLayout =
      storyNeedsPageFields(needs) ||
      (story.anchoredDrawings?.length ?? 0) > 0 ||
      (placement.onEvenSide === true && story.positionedContent === true);
    return placeStory(
      placement,
      needsPerPageLayout ? layoutStoryForPage(placement, pageContext) : story
    );
  };

  const shellAt = (index: number): SheetShell => {
    const onPage = geometryAt(index);
    // `w:display` asks about the page's place in ITS section.
    const pageBorders = pageBorderFrame(inputs.pageBorders, onPage, index === 0);
    return {
      ...(geometry.evenPageMargin ? { contentLeft: onPage.margin.left } : {}),
      insets: inputs.insetsFor(index),
      ...(pageBorders ? { pageBorders } : {}),
    };
  };

  /**
   * The wrap zones the header and footer of local page `index` lay over its body, resolved on
   * the page being filled so newly minted pages wrap too. `omitHidden` leaves out hidden
   * records (`refusalYieldsHiddenFurniture`).
   */
  const furnitureZonesFor = (index: number, omitHidden = false): readonly ExclusionZone[] => {
    const box = pageBox(index);
    const insets = inputs.insetsFor(index);
    return furnitureDrawingExclusionsForPage(
      {
        box,
        contentBox: {
          x: box.x + geometryAt(index).margin.left,
          y: box.y + insets.top,
          width: inputs.contentWidth,
          height: insets.height,
        },
        header: furnitureFor('header', index, box),
        footer: furnitureFor('footer', index, box),
      },
      omitHidden
    );
  };

  return { pageBox, variantFor, furnitureFor, shellAt, furnitureZonesFor };
}
