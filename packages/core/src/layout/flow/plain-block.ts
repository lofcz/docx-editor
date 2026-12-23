// Blocks that the flow makes itself, beside those of the text: separators, the paragraphs of
// notes at the end of a section, and the one block of a section without text.

import type {
  BlockBox,
  BlockRules,
  LineProfile,
  ParagraphProfile,
  SpacingFacts,
} from '../boxes/block-box.ts';
import type { FlowBlock } from './page-filler.ts';

const NO_SPACING: SpacingFacts = {
  contextual: false,
  style: null,
  opensWith: undefined,
  closesWith: undefined,
  list: null,
  endsInList: false,
  inList: { before: 0, after: 0 },
  automaticBefore: false,
  floats: false,
};
const PLAIN_RULES: BlockRules = {
  spaceBefore: 0,
  spaceAfter: 0,
  spacing: NO_SPACING,
  keepNext: false,
  keepLines: false,
  widowControl: false,
  breakBefore: false,
  closesSection: null,
  emptyMark: null,
  frame: null,
  groupKey: '',
  fillKey: '',
  borders: { top: 0, between: 0, betweenGap: 0, bottom: 0 },
};

/** Lines of these heights. `offsets` has the start of every line and the end of the last. */
export const plainParagraph = (
  offsets: readonly number[],
  heights: readonly number[],
  rules: Partial<BlockRules>
): ParagraphProfile => ({
  kind: 'paragraph',
  lines: {
    offsets: Int32Array.from(offsets),
    heights: Float64Array.from(heights),
    hangs: null,
    topTrims: null,
    flags: new Uint8Array(heights.length),
  } satisfies LineProfile,
  rules: { ...PLAIN_RULES, ...rules },
  notes: [],
  anchors: [],
});

const PLAIN = 'plain';
/** The box holds no text of the story. */
export const isPlainBox = ({ input }: BlockBox): boolean => input.environment === PLAIN;

export const plainBox = (
  content: object,
  profile: ParagraphProfile,
  widthPt: number
): BlockBox => ({
  input: { block: '', content, widthPt, environment: PLAIN },
  profile,
  reads: [],
});

/**
 * The block of a section without text. It has no line, so a page that starts with it stays empty
 * and shows the sheet, header and footer of its section.
 */
export const emptySection = (section: string, widthPt: number): FlowBlock => ({
  id: `${section}/empty`,
  box: plainBox(EMPTY, plainParagraph([0], [], {}), widthPt),
  space: { before: 0, after: 0 },
  section,
  opensSection: true,
  closesSection: true,
});
const EMPTY = {};
