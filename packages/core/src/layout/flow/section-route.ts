// Which sections today's driver still lays out, and why. It goes with `legacy-routes.ts`.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { NOTE, paragraphContentFlags } from '../../store/package/paragraph-content-flags.ts';
import type { ParagraphBox } from '../boxes/paragraph-boxes.ts';
import { anchoredDrawingAtomsInParagraph } from '../drawing-atom-walk.ts';
import type { InlineDrawingLayoutContext } from '../inline-drawing-source.ts';
import { walkStoryParagraphs } from '../story-paragraph-walk.ts';
import type { PreparedBlock, SectionPrepass } from '../section-prepass-types.ts';
import type { BlockLayoutOptions } from '../semantic-layout-options.ts';
import type { LegacyFlowFeature } from './legacy-routes.ts';

export interface RoutedSection {
  readonly options: BlockLayoutOptions;
  readonly prepass: SectionPrepass;
  readonly columns: number;
  /** Text wraps around something in the header, the footer or an earlier part of the sheet. */
  readonly wrapsFurniture: boolean;
  /** Pages of the section have text areas of different heights. */
  readonly heightsDiffer: boolean;
}

/** The first feature of the section that the page flow does not lay out yet, or null. */
export function legacyFeatureOf(section: RoutedSection): LegacyFlowFeature | null {
  const { options, prepass, columns, wrapsFurniture, heightsDiffer } = section;
  if (options.pageIndexStart !== undefined || prepass.savedMarks.size > 0) return 'sections';
  if (columns > 1) return 'columns';
  if (options.pageBottomReserves?.size) return 'footnotes';
  if (heightsDiffer || options.geometry.evenPageMargin) return 'headers';
  if (prepass.positioned.positionedTables.length > 0) return 'positioned-tables';
  if (wrapsFurniture || options.drawingExclusionZonesByPage?.size) return 'anchored-drawings';
  if (options.disabledParagraphFrameIds?.size) return 'frames';
  return null;
}

const tableFeatures = new WeakMap<OoxmlElement, LegacyFlowFeature | 'none'>();

/** Notes and floats in cells: the profile of a table does not name them yet. */
function featureOfTable(
  table: OoxmlElement,
  drawings: InlineDrawingLayoutContext | undefined
): LegacyFlowFeature | null {
  let known = tableFeatures.get(table);
  if (!known) {
    known = 'none';
    for (const paragraph of walkStoryParagraphs([table])) {
      if (paragraphContentFlags(paragraph) & NOTE) known = 'footnotes';
      else if (drawings && anchoredDrawingAtomsInParagraph(paragraph, drawings).length > 0)
        known = 'anchored-drawings';
      if (known !== 'none') break;
    }
    tableFeatures.set(table, known);
  }
  return known === 'none' ? null : known;
}

export function legacyFeatureOfBlock(
  entry: PreparedBlock,
  drawings: InlineDrawingLayoutContext | undefined
): LegacyFlowFeature | null {
  if (entry.kind === 'table') return featureOfTable(entry.table, drawings);
  return entry.frame ? 'frames' : null;
}

export function legacyFeatureOfBox({
  profile: { notes, anchors, rules },
}: ParagraphBox): LegacyFlowFeature | null {
  if (notes.length > 0) return 'footnotes';
  if (anchors.length > 0) return 'anchored-drawings';
  return rules.closesSection ? 'sections' : null;
}
