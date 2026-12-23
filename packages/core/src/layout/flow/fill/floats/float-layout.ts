// What the floats of a page need of the document: its paragraphs as prepared for breaking, their
// order, and the frame of the sheet that anchors measure from.

import type { ParagraphLinesContext, PreparedParagraph } from '../../../boxes/paragraph-lines.ts';
import type { BodyAnchorFrameBase } from '../../../body-flow-helpers.ts';
import type { ExclusionZone } from '../../../drawing-exclusion.ts';
import type { ResolvedSectionColumns } from '../../../section-columns.ts';
import type { PreparedBlock } from '../../../section-prepass-types.ts';

export interface FloatLayout {
  readonly context: ParagraphLinesContext;
  /** The place of a block in its section, and the block at a place. */
  positionOf(block: string): number;
  blockAt(position: number): PreparedBlock | undefined;
  /** The paragraph at a place, prepared for a column of another width. */
  paragraphAt(position: number, width: number): PreparedParagraph | undefined;
  /** The place of the paragraph that anchors a drawing. */
  anchorOf(drawing: string): number | undefined;
  /** The order of all paragraphs of the section, those in cells included. */
  readonly order: Pick<ReadonlyMap<string, number>, 'get'>;
  readonly columns: ResolvedSectionColumns;
  /** The width of the text area. */
  readonly contentWidth: number;
  /** The sheet of the page, with the text area ending at `bottom`. */
  frame(bottom: number): BodyAnchorFrameBase;
  /** What stands on the sheet before its text: objects of the header, or of a section above. */
  readonly standing: readonly ExclusionZone[];
}
