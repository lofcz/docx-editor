// One section of the story, ready for the page flow: its blocks prepared, its geometry, its header
// and footer, and what its paragraphs and tables are laid out with.
//
// The work follows the change: only the blocks that differ from the last pass are prepared. The
// flow fills pages from the result. Until it lays out every section, the old driver reads the
// same values (`driver`).

import { isContentControlPlaceholder } from './content-control-placeholder.ts';
import { styleSeparatorToken } from './style-separator-group.ts';
import * as sectionBoxes from './boxes/section-boxes.ts';
import type { ParagraphLinesContext } from './boxes/paragraph-lines.ts';
import { resolveParagraphFrame } from './paragraph-drop-cap.ts';
import { continuedPageZones, continuedWrapFlags } from './continued-page-zones.ts';
import { retainedFurnitureWrap } from './furniture-drawing-exclusion.ts';
import { tocIdsToken, type TocIdSets } from './toc-id-sets.ts';
import * as sectionPrep from './section-preparation.ts';
import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { WML_MAIN_DOCUMENT_PART } from '../store/package/opc-names.ts';
import {
  aggregateParagraphTokensForTableBlock,
  framedTokenJoin,
  listTokenForTableBlock,
  paragraphLayoutKey,
  retainPassBreakKeys,
  withDrawingContext,
} from './layout-cache.ts';
import { DEFAULT_REVISION_DISPLAY_MODE } from './revision-projection.ts';
import { paragraphKeeps } from './pagination-keeps.ts';
import { prepareParagraphBreakInputs } from './paragraph-break-request.ts';
import { resolveParagraphLayoutInputs } from './style-cascade.ts';
import { paragraphBorderGroupKey, paragraphFillGroupKey } from './cell-border-groups.ts';
import { createLeadingBreakGroups } from './leading-break-border-group.ts';
import { prepareLargeTableStructures } from './semantic-table.ts';
import { bodyAnchorFrameBase } from './body-flow-helpers.ts';
import { isBareSectionMark } from './section-mark-break.ts';
import { tableKeepFlow } from './table-row-keeps.ts';
import { pageClipRegion } from './drawing-layout.ts';
import { exclusionLayoutToken } from './drawing-exclusion.ts';
import { drawingTokenForTableBlockMemo } from './inline-drawing-source.ts';
import { furnitureLayoutContext } from './hf-layout.ts';
import type { BodyPageFieldContext } from './field-page-furniture.ts';
import { createSectionPageFurniture } from './section-page-furniture.ts';
import { createPageContentInsets } from './page-furniture-insets.ts';
import { layoutPassContextKey } from './layout-pass-context-key.ts';
import { DEFAULT_SECTION_PROPERTIES } from './section-properties.ts';
import { geometryOnPage } from './page-geometry.ts';
import { resolveSectionColumns } from './section-columns.ts';
import * as blockSpace from './block-reservations.ts';
import { passProducerOf } from './pass-producer.ts';
import type { PageRecord } from './semantic-records.ts';
import { listItemToken, markerFlowToken } from './list-marker-reuse.ts';
import { refTokenForTableBlock } from './field-ref.ts';
import { createListFirstLineMetrics } from './list-marker.ts';
import { hostedStoryFlowDeps, layoutTextboxStory } from './textbox-story-layout.ts';
import { preparedBlocks, preparedKeyScope } from './prepared-block-memo.ts';
import { tableOpening } from './table-opening.ts';
import type { BlockLayoutOptions } from './semantic-layout-options.ts';
import type { PreparedBlock } from './section-prepass-types.ts';
import { sectionBlocks, type SectionBlocks } from './section-blocks.ts';
import { sectionFeatures } from './section-features.ts';
import { tableInputsOf } from './boxes/table-inputs.ts';
import type { DrivenSection } from './flow/flow-section.ts';

/**
 * The section that `bodies` make up: `section` for the flow, `driver` for the old driver. In steps
 * (`LayoutSteps`), because the first pass over a long section takes long.
 */
export function* sectionPass(
  bodies: readonly OoxmlElement[],
  revision: number,
  options: BlockLayoutOptions
) {
  const geometry = options.geometry;
  const contentWidthForReflow = geometry.width - geometry.margin.left - geometry.margin.right;
  const columns = resolveSectionColumns(
    options.sectionColumns ?? DEFAULT_SECTION_PROPERTIES.columns,
    contentWidthForReflow
  );
  const keyScope = preparedKeyScope(options.cache);
  const keyFor = options.cache?.keyFor?.bind(options.cache) ?? paragraphLayoutKey;

  const measurer = options.measurer;
  const cache = options.cache;
  // Defaults to a constant deliberately NAMED for the risk: fonts resolve asynchronously, so
  // a caller that swaps the measurer without changing this is served the pre-font layout for
  // the rest of the session. The style-cascade token is folded in so a different styles part
  // cannot reuse breaks measured under another inheritance table.
  const styleCascade = options.styleCascade;
  const listItems = options.listItems;
  const refFields = options.refFields;
  // The default-tab interval moves every default-interval tab, and the prepared-block memo
  // is keyed by producer — so it belongs here rather than only in the per-paragraph token.
  const defaultTabStopPt = options.defaultTabStopPt;
  const displayMode = options.displayMode ?? DEFAULT_REVISION_DISPLAY_MODE;
  const authorFilter = options.revisionAuthorFilter;
  const showsMarkup = displayMode === 'all-markup';
  const tocChromeParagraphIds = options.tocFieldChromeParagraphIds;
  const emptyTocPlaceholderIds = options.emptyTocPlaceholderParagraphIds;
  const emptyTocSuppressedResultIds = options.emptyTocSuppressedResultParagraphIds;
  const tocIds: TocIdSets = {
    chrome: tocChromeParagraphIds,
    placeholder: emptyTocPlaceholderIds,
    suppressed: emptyTocSuppressedResultIds,
  };
  /** `''` for a part with no TOC, which skips the per-block verdict scan entirely. */
  const tocToken = tocIdsToken(tocIds);
  // In `producer`, not beside it in the section context: a note mark is measured INTO the
  // broken lines, so the break cache holds the citation's width under a key built from
  // this. Keying only the section left a warm cache serving `1`-wide slots to roman marks.
  //
  // NOT THE NUMBER OF LIST ITEMS. `producer` is in the session context, in every paragraph's
  // break-cache key and in the prepared-block memo, so folding a COUNT in meant one Enter in
  // a list re-measured every paragraph in the document and rebuilt every page — while two
  // different numbering states with the same count still hashed the same. What a numbering
  // change actually affects is each list paragraph, and each one carries its own
  // `listItem.cacheToken` in its key and in the memo above.
  const producer = passProducerOf(
    options.disabledParagraphFrameIds?.size
      ? framedTokenJoin([
          options.producer ?? '',
          framedTokenJoin([...options.disabledParagraphFrameIds].sort()),
        ])
      : options.producer,
    styleCascade,
    options.noteMarks,
    defaultTabStopPt,
    displayMode,
    authorFilter,
    options.bodyPageNumberFormat,
    options.compatibilityMode
  );

  // Prepass and incremental keys use the first region. Placement re-prepares a block when it
  // enters an unequal-width later column; multi-column passes conservatively skip resume.
  const contentWidth = columns.widths[0]!;
  const keptTables = tableKeepFlow(options, contentWidth, styleCascade);

  // PAGE FURNITURE. A header taller than the top-margin remainder pushes that page's content
  // area down, by the variant the page itself shows (`page-furniture-insets.ts`).
  const furniture = options.furniture;
  const headerDistance = geometry.headerDistance ?? 36;
  const footerDistance = geometry.footerDistance ?? 36;
  const session = options.session;
  const lineCounterStart = options.lineCounterStart ?? 0;
  const furniturePageNumberStart =
    options.furniturePageNumberStart ?? (options.pageIndexStart ?? 0) + 1;
  const hostNumber = options.continuedPageFurniture?.pageFieldSource?.pageNumber;
  const furnitureContext =
    furnitureLayoutContext(furniture, headerDistance, footerDistance, options.titlePageIndex) +
    (furniture?.evenAndOddHeaders || geometry.evenPageMargin
      ? `|fp:${furniturePageNumberStart & 1}${hostNumber === undefined ? '' : hostNumber & 1}`
      : '');
  const geometryAt = (i: number) =>
    geometryOnPage(geometry, (i ? undefined : hostNumber) ?? furniturePageNumberStart + i);
  const flowStartY = options.flowStartY ?? 0;
  const spaceBeforeCarry = options.spaceBeforeCarry ?? 0;
  // Physical sheet position remains separate from displayed header/footer numbering.
  const pageIndexStart = options.pageIndexStart ?? 0;
  const insetsFor = createPageContentInsets({
    ...(furniture ? { furniture } : {}),
    pageHeight: geometry.height,
    marginTop: geometry.margin.top,
    marginBottom: geometry.margin.bottom,
    headerDistance,
    footerDistance,
    pageIndexStart,
    pageNumberStart: furniturePageNumberStart,
    ...(options.continuedPageInsets ? { continuedPageInsets: options.continuedPageInsets } : {}),
    ...(options.titlePageIndex ? { titlePageIndex: options.titlePageIndex } : {}),
  });
  /**
   * What the body flow measures a page-field placeholder against.
   *
   * The section's `w:pgNumType/@w:fmt` rides along as the format a PAGE field without
   * switches renders in. A section is one format, so this is fixed for the pass.
   */
  const bodyPageFieldContext: BodyPageFieldContext = Object.freeze(
    options.bodyPageNumberFormat !== undefined ? { format: options.bodyPageNumberFormat } : {}
  );
  const leadingBreakGroups = createLeadingBreakGroups(options, bodyPageFieldContext);

  const columnRegionBottom = options.columnRegionBottom;
  const columnRegionPage = options.columnRegionPage ?? 0;
  const continuedInsets = options.continuedPageInsets;
  // Local page 0 of a continued section IS the host sheet: its text wraps around the host's
  // header and footer drawings (never this section's) and the floats earlier sections left.
  const continuedZones =
    continuedInsets && options.continuedPageFurniture
      ? continuedPageZones(
          options.continuedPageFurniture,
          continuedInsets,
          geometryAt(0).margin.left,
          contentWidthForReflow,
          {
            omitHiddenFurniture: options.yieldHiddenFurnitureZones,
            drawingLayout: options.inlineDrawingLayout,
          }
        )
      : undefined;
  const contextFor = layoutPassContextKey({
    geometry,
    flowStartY,
    spaceBeforeCarry,
    continuedInsets,
    continuedZones: continuedZones ? exclusionLayoutToken(continuedZones) : '',
    furnitureContext,
    columns,
    columnRegionBottom,
    columnRegionPage,
    sectionPageBorders: options.sectionPageBorders,
    sectionMarkCollapses: options.sectionMarkCollapses,
  });

  const pages: PageRecord[] = [];
  // Built HERE, above the unchanged-pass early return below, not beside the flow that uses it.
  // `overflowShellAt` is handed to the notes pass by that return; a closure over a `const`
  // declared after it would stay in its temporal dead zone, as the rest never runs there.
  const sectionFurniture = createSectionPageFurniture({
    ...(furniture ? { furniture } : {}),
    geometry,
    headerDistance,
    footerDistance,
    pageIndexStart,
    pageNumberStart: furniturePageNumberStart,
    hostPageNumber: hostNumber,
    ...(options.titlePageIndex ? { titlePageIndex: options.titlePageIndex } : {}),
    contentWidth: contentWidthForReflow,
    insetsFor,
    completedPages: pages,
    ...(options.sectionPageBorders ? { pageBorders: options.sectionPageBorders } : {}),
  });
  const { pageBox, overflowShellAt, furnitureZonesFor, pageShell } = sectionFurniture;

  const { furnitureHasWrap, furnitureHoldsTables, admission } = continuedWrapFlags(
    retainedFurnitureWrap(furniture, options.yieldHiddenFurnitureZones, furnitureZonesFor),
    continuedZones
  );

  // Prepass: everything needed to KEY a paragraph, before any of them is placed. Resuming
  // means knowing where the first change is, and that cannot be discovered while walking.
  //
  // Memoized on NODE IDENTITY: a paragraph the commit did not touch is the same object, and
  // its properties, indents and key derive from nothing but the node, the available width
  // and the producer. Recomputing the key — a serialization of the paragraph's subtree —
  // for every paragraph on every pass made the prepass, not placement, the cost of an
  // incremental layout: a one-character edit re-keyed the entire document.
  // Constant per pass. `withDrawingContext` folds it into EVERY per-block drawing token
  // and into the prepass epoch below, so key namespacing and memo validity can never
  // disagree about which context minted a key — including a caller that supplies tokens
  // while toggling the context, which a fallback-only namespace could not separate.
  const hasInlineDrawingContext = options.inlineDrawingLayout !== undefined;
  // Body textbox stories flow without a page-field context: a PAGE field inside a body text
  // box contributes only its cached result, like a direct body field.
  const layoutTextboxStoryForBody = (
    projection: import('../store/package/drawing-projection.ts').DrawingProjection
  ) =>
    layoutTextboxStory(projection, {
      measurer,
      producer,
      cache,
      styleCascade,
      ...(defaultTabStopPt !== undefined ? { defaultTabStopPt } : {}),
      compatibilityMode: options.compatibilityMode,
      maxUnwrappedBoxWidthPt: contentWidthForReflow,
      ...(displayMode ? { displayMode } : {}),
      ...(authorFilter ? { revisionAuthorFilter: authorFilter } : {}),
      ...(options.documentProperties ? { documentProperties: options.documentProperties } : {}),
      ...(options.projectLink ? { projectLink: options.projectLink } : {}),
      ...(options.projectFieldLink ? { projectFieldLink: options.projectFieldLink } : {}),
      showFieldCodes: options.showFieldCodes,
      ...(options.numberingIndex ? { numberingIndex: options.numberingIndex } : {}),
      inlineDrawingLayout: options.inlineDrawingLayout,
      drawingTokenForParagraph: options.drawingTokenForParagraph,
      projectionTokenForParagraph: options.projectionTokenForParagraph,
      projectionTokenForTable: options.projectionTokenForTable,
    });
  // ONE capability for every hosted-story fold of this flow. The prepass block fold and
  // the cell lane below therefore cannot drift to different numbering inputs, and a future
  // lane cannot publish hosted stories without carrying the invalidation provider too.
  const hostedStory = hasInlineDrawingContext
    ? hostedStoryFlowDeps(
        layoutTextboxStoryForBody,
        options.numberingIndex,
        styleCascade,
        displayMode,
        authorFilter
      )
    : undefined;
  const marksPageBreak = options.sectionMarkCollapses !== true;
  const prepareBlock = (block: OoxmlElement, availableWidth: number): PreparedBlock => {
    // The RAW token, compared by the memo below so a table's kilobyte aggregate keeps its
    // identity fast path; the context joins only when a key is actually built. `||`, not
    // `??`, matching the cell lane: a per-paragraph callback answering `''` falls through
    // to the document-wide token.
    const paragraphDrawingToken =
      block.kind === 'paragraph'
        ? styleSeparatorToken(block, options.drawingTokenForParagraph) ||
          options.drawingLayoutToken ||
          ''
        : block.kind === 'table' && options.drawingTokenForParagraph
          ? drawingTokenForTableBlockMemo(
              block,
              options.drawingLayoutEpoch,
              options.drawingTokenForParagraph
            ) ||
            options.drawingLayoutToken ||
            ''
          : options.drawingLayoutToken || '';
    const projectionToken = `${
      block.kind === 'paragraph'
        ? styleSeparatorToken(block, options.projectionTokenForParagraph)
        : block.kind === 'table' && options.projectionTokenForParagraph
          ? (options.projectionTokenForTable?.(block) ??
            aggregateParagraphTokensForTableBlock(block, options.projectionTokenForParagraph))
          : ''
    }${blockSpace.blockReservationToken(options.blockReservations, block.id)}|${options.paragraphLineUnitPt ?? '-'}`;
    // A TABLE'S LIST STATE IS ITS CELLS'. `listItems` is keyed by PARAGRAPH, and a numbered
    // list that continues inside a table cell has its markers there — so reading the table's
    // own id gave an empty token, and a renumbering that left the table's flow key untouched
    // reused the cell markers verbatim. The drawing token aggregates for the same reason.
    // The list state of any text-box story this block hosts, for the same reason the drawing
    // token aggregates hosted-story atoms: a box's markers come from `numbering.xml`, and a
    // numbering edit moves nothing else in this block's key.
    const hostedListToken = styleSeparatorToken(block, hostedStory?.hostedListTokenForParagraph);
    // Length-framed pair: both sides embed file-influenced marker text (and the table
    // aggregate itself contains NULs), so no separator join stays injective.
    const ownListToken =
      block.kind === 'table'
        ? listTokenForTableBlock(block, listItems, styleCascade)
        : listItemToken(listItems?.get(block.id));
    const listToken =
      ownListToken === '' && hostedListToken === ''
        ? ''
        : framedTokenJoin([ownListToken, hostedListToken]);
    // The RESOLVED VALUES this block's REF fields paint. The block's own subtree is identical
    // after a renumbering edit elsewhere, so only this token can invalidate its memo and key.
    const refToken =
      refFields === undefined
        ? ''
        : block.kind === 'table'
          ? refTokenForTableBlock(block, refFields)
          : styleSeparatorToken(block, (member) => refFields.tokenForParagraph(member.id));
    const frameMode = options.disabledParagraphFrameIds?.has(block.id)
      ? 'off'
      : columns.count === 1
        ? 'body'
        : 'page';
    const memo = preparedBlocks.get(block);
    if (
      memo &&
      memo.keyScope === keyScope &&
      memo.contentWidth === availableWidth &&
      memo.frameMode === frameMode &&
      memo.marksPageBreak === marksPageBreak &&
      memo.producer === producer &&
      memo.drawingToken === paragraphDrawingToken &&
      memo.projectionToken === projectionToken &&
      memo.listToken === listToken &&
      memo.refToken === refToken &&
      memo.drawingContext === hasInlineDrawingContext
    ) {
      return memo.entry;
    }
    const keyedDrawingToken = withDrawingContext(paragraphDrawingToken, hasInlineDrawingContext);
    let entry: PreparedBlock;
    if (block.kind === 'table') {
      // Include cell and hosted-story list tokens to invalidate keys after renumbering.
      entry = {
        kind: 'table',
        table: block,
        opening: tableOpening(block, options),
        key: keyFor({
          paragraph: block,
          properties: [
            ...(listToken ? [{ localName: 'list', attributes: { token: listToken } }] : []),
            ...(refToken ? [{ localName: 'refFields', attributes: { token: refToken } }] : []),
          ],
          width: availableWidth,
          producer,
          drawingToken: keyedDrawingToken,
          projectionToken,
        }),
      };
    } else {
      const listItem = isContentControlPlaceholder(block) ? undefined : listItems?.get(block.id);
      let preparedParagraph = blockSpace.resolveInsetParagraph(
        options.blockReservations,
        block,
        availableWidth,
        styleCascade,
        listItem,
        options.paragraphLineUnitPt
      );
      const frame =
        frameMode !== 'off'
          ? resolveParagraphFrame(
              block,
              preparedParagraph,
              measurer,
              styleCascade,
              options.inlineDrawingLayout,
              options.compatibilityMode,
              frameMode === 'page'
            )
          : undefined;
      if (frame)
        preparedParagraph = resolveParagraphLayoutInputs(
          block,
          frame.width,
          styleCascade,
          listItem,
          undefined,
          false,
          options.paragraphLineUnitPt
        );
      const {
        props,
        indent,
        available,
        alignment,
        spacing,
        lineSpacing,
        contextualSpacing,
        styleId,
        outlineLevel,
        inheritedRunProperties,
        markRunProperties,
      } = preparedParagraph;
      // ECMA-376 Part 1 §17.6.18 w:sectPr (CT_SectPr), §17.3.1.24 w:pBdr (CT_PBdr)
      // and §17.3.1.31 w:shd (CT_Shd). A bare mark has no paragraph border. When a
      // continuous section follows (§17.6.22 w:type, CT_SectType), its line can retain shading.
      const bareMark = !listItem && isBareSectionMark(block);
      const borders = bareMark ? {} : preparedParagraph.borders;
      const shading = bareMark && marksPageBreak ? undefined : preparedParagraph.shading;
      const { tabStops, properties: breakProperties } = prepareParagraphBreakInputs(
        preparedParagraph,
        defaultTabStopPt,
        { listToken: markerFlowToken(listItem), hostedListToken, refToken }
      );
      entry = {
        kind: 'paragraph',
        ...(frame ? { frame } : {}),
        paragraph: block,
        props,
        indent,
        available,
        alignment,
        spacing,
        lineSpacing,
        contextualSpacing,
        styleId,
        outlineLevel,
        borders,
        // The box's own INSETS, not its resolved edges. `available` is
        // `contentWidth - indent.left - indent.right`, so keying on `indent.left + available`
        // folded the CONTENT WIDTH into the group's identity — and a multi-column section
        // prepares the prepass at column 0's width while placing each block at the width of
        // the column it lands in. With unequal columns those two never agreed, so grouping
        // collapsed outside column 0 and every paragraph there drew its own box. Which
        // column a paragraph lands in is a layout outcome; the group is an authored
        // relationship between neighbours, and only the authored insets may decide it.
        borderGroupKey: paragraphBorderGroupKey({ borders, indent, props }),
        shading,
        fillGroupKey: paragraphFillGroupKey({ shading, borders, indent, props }),
        inheritedRunProperties,
        markRunProperties,
        tabStops,
        keeps: blockSpace.groupedKeeps(options.blockReservations, block.id, paragraphKeeps(props)),
        ...(listItem ? { listItem } : {}),
        key: keyFor({
          paragraph: block,
          properties: breakProperties,
          width: available,
          producer,
          drawingToken: keyedDrawingToken,
          projectionToken,
        }),
      };
    }
    preparedBlocks.set(block, {
      keyScope,
      contentWidth: availableWidth,
      frameMode,
      marksPageBreak,
      producer,
      drawingToken: paragraphDrawingToken,
      projectionToken,
      listToken,
      refToken,
      drawingContext: hasInlineDrawingContext,
      entry,
    });
    return entry;
  };
  const { framePolicy, drawingEpoch, baseProjectionEpoch, projectionEpoch } =
    sectionPrep.prepassEpochs(options, columns.count, hasInlineDrawingContext);
  const blocksMemo = session?.prepass as SectionBlocks | null | undefined;
  const blocks = yield* sectionBlocks(blocksMemo, {
    bodies,
    listItems,
    inputs: {
      keyScope,
      framePolicy,
      drawingEpoch,
      baseProjectionEpoch,
      blockReservations: options.blockReservations,
      projectionEpoch,
      producer,
      contentWidth,
      styleCascade,
      numberingIndex: options.numberingIndex,
      tocToken,
      refToken: refFields?.valuesToken ?? '',
    },
    lineUnitPt: options.paragraphLineUnitPt,
    open: (changed) =>
      prepareLargeTableStructures(
        changed,
        contentWidth,
        styleCascade,
        displayMode,
        authorFilter,
        options.compatibilityMode
      ),
    prepare: (block) => prepareBlock(block, contentWidth),
  });
  const epochsKnown = drawingEpoch !== null && projectionEpoch !== null;
  if (session && epochsKnown) session.prepass = blocks;
  /** Retain the whole document's live keys — block keys plus recorded table-cell keys. */
  const publishRetainedKeys = (): void =>
    retainPassBreakKeys(
      cache,
      options.retainKeys,
      () => blocks.prepared.map((entry) => entry.key),
      () => blocks.prepared.flatMap((entry) => (entry.kind === 'table' ? [entry.table] : []))
    );

  const linesContext: ParagraphLinesContext = {
    options,
    measurer,
    producer,
    styleCascade,
    displayMode,
    authorFilter,
    refFields,
    bodyPageFields: bodyPageFieldContext,
    hostedStory,
    firstLineSlotOf: createListFirstLineMetrics(listItems, measurer),
  };
  const paragraphBoxes = sectionBoxes.enterSectionBoxes(session, blocks, epochsKnown, {
    context: linesContext,
    cache,
    listItems,
    columns,
  });

  const tableInputs = tableInputsOf(linesContext, cache, blocks.prepared);
  sectionBoxes.keepTableInputs(session, tableInputs);

  const section: DrivenSection = {
    routed: {
      options,
      features: yield* sectionFeatures(bodies, options, contentWidthForReflow),
      savedMarks: blocks.savedMarks,
      columns: columns.count,
      wrapsFurniture: furnitureHasWrap || continuedZones !== undefined,
      heightsDiffer: [1, 2].some((page) => insetsFor(page).height !== insetsFor(0).height),
    },
    blocks,
    prepared: blocks.prepared,
    boxes: paragraphBoxes,
    context: linesContext,
    tables: tableInputs,
    listItems,
    geometry,
    column: { left: columns.lefts[0]!, width: contentWidth },
    heightOf: (page) => Math.max(1, insetsFor(page).height),
    joins: leadingBreakGroups.joins,
    shell: contextFor(''),
    shellOf: pageShell,
    clipOf: (page) =>
      pageClipRegion(
        bodyAnchorFrameBase({
          pageNumber: page + 1,
          onPageParityRead: () => undefined,
          geometry,
          insets: insetsFor(page),
          contentWidth,
          contentHeight: Math.max(1, insetsFor(page).height),
          ownerPartName: options.inlineDrawingLayout?.ownerPartName ?? WML_MAIN_DOCUMENT_PART,
          compatibilityMode: options.compatibilityMode,
        })
      ),
    columns,
    revision,
    lineCounterStart,
  };
  return {
    section,
    driver: {
      displayMode,
      showsMarkup,
      tocChromeParagraphIds,
      emptyTocPlaceholderIds,
      emptyTocSuppressedResultIds,
      tocIds,
      producer,
      contentWidth,
      keptTables,
      lineCounterStart,
      geometryAt,
      flowStartY,
      spaceBeforeCarry,
      pageIndexStart,
      insetsFor,
      leadingBreakGroups,
      columnRegionPage,
      continuedZones,
      contextFor,
      pages,
      pageBox,
      overflowShellAt,
      pageShell,
      furnitureZonesFor,
      furnitureHasWrap,
      furnitureHoldsTables,
      admission,
      hostedStory,
      prepareBlock,
      blocks,
      publishRetainedKeys,
      linesContext,
      paragraphBoxes,
      tableInputs,
      blocksMemo,
    },
  };
}
