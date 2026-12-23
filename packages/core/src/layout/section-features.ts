// What the blocks of a section ask of its pages: pictures and tables that text runs beside, frames
// and notes.
//
// A pass has to know whether anything in the section can move other text before it places the
// first line. That is a question about every block, and an edit changes the answer for the blocks
// it touches. So the section keeps a count for each feature, and a pass moves the counts on by
// the run that changed.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { DRAWING, NOTE, paragraphContentFlags } from '../store/package/paragraph-content-flags.ts';
import { changedRun } from './block-run.ts';
import { anchoredDrawingAtomsInParagraph } from './drawing-atom-walk.ts';
import type { InlineDrawingLayoutContext } from './inline-drawing-source.ts';
import type { LayoutSession } from './layout-session.ts';
import type { LayoutSteps } from './layout-steps.ts';
import { hasStyleFrames, isFramedBlock } from './paragraph-frame-exclusion.ts';
import { DEFAULT_REVISION_DISPLAY_MODE } from './revision-projection.ts';
import { paragraphSectionNode } from './section-properties.ts';
import type { BlockLayoutOptions } from './semantic-layout-options.ts';
import {
  LARGE_TABLE_CHILDREN,
  prepareLargeTableStructures,
  readTableStructure,
} from './semantic-table.ts';
import { tableParagraphRows } from './story-paragraph-walk.ts';
import { resolveParagraphLayoutInputs } from './style-cascade.ts';

/** How many blocks of a section have each feature. */
export interface SectionFeatures {
  /** A drawing with a place of its own (`wp:anchor`, ECMA-376 Part 1, 20.4.2.3), in a cell too. */
  readonly anchors: number;
  /** A paragraph in a text frame (`w:framePr`, 17.3.1.11). */
  readonly frames: number;
  /** A table with a place of its own (`w:tblpPr`, 17.4.57). */
  readonly floatingTables: number;
  /** A reference to a footnote or an endnote (17.11.14, 17.11.7), in a cell too. */
  readonly notes: number;
  /** A paragraph that ends a section (`w:sectPr` in its properties, 17.6.18). */
  readonly sectionMarks: number;
  /** Any of the first three that can take room from other text. */
  readonly wraps: number;
}

type Feature = keyof SectionFeatures;
type FeatureSet = Readonly<Record<Feature, boolean>>;

const NONE: FeatureSet = {
  anchors: false,
  frames: false,
  floatingTables: false,
  notes: false,
  sectionMarks: false,
  wraps: false,
};

/** What the features of a block are read with, besides the block. */
interface FeatureInputs {
  readonly drawings: InlineDrawingLayoutContext | undefined;
  readonly epoch: string | undefined;
  readonly styles: BlockLayoutOptions['styleCascade'];
  readonly mode: BlockLayoutOptions['displayMode'];
  readonly authors: BlockLayoutOptions['revisionAuthorFilter'];
  readonly compatibilityMode: number | undefined;
  readonly width: number;
}

const featureInputs = (options: BlockLayoutOptions, width: number): FeatureInputs => ({
  drawings: options.inlineDrawingLayout,
  epoch: options.drawingLayoutEpoch,
  styles: options.styleCascade,
  mode: options.displayMode,
  authors: options.revisionAuthorFilter,
  compatibilityMode: options.compatibilityMode,
  width,
});

/** Two passes with one drawing epoch find the same drawings, whatever object they ask. */
const sameInputs = (left: FeatureInputs, right: FeatureInputs): boolean =>
  (left.drawings === right.drawings ||
    (left.drawings !== undefined &&
      right.drawings !== undefined &&
      left.epoch !== undefined &&
      left.epoch === right.epoch)) &&
  left.styles === right.styles &&
  left.mode === right.mode &&
  left.authors === right.authors &&
  left.compatibilityMode === right.compatibilityMode &&
  left.width === right.width;

/** The drawings and notes of one paragraph, or of the paragraphs of a table. */
function contentOf(
  paragraphs: Iterable<OoxmlElement>,
  { drawings }: FeatureInputs
): { readonly anchors: boolean; readonly notes: boolean } {
  let [anchors, notes] = [false, false];
  for (const paragraph of paragraphs) {
    const flags = paragraphContentFlags(paragraph);
    notes ||= (flags & NOTE) !== 0;
    anchors ||=
      drawings !== undefined &&
      (flags & DRAWING) !== 0 &&
      anchoredDrawingAtomsInParagraph(paragraph, drawings).length > 0;
  }
  return { anchors, notes };
}

function* paragraphsOfTable(table: OoxmlElement): Iterable<OoxmlElement> {
  for (const paragraphs of tableParagraphRows(table, undefined, false)) yield* paragraphs;
}

/** Whether a paragraph or its style names a text frame. */
const isInFrame = (paragraph: OoxmlElement, { styles, width }: FeatureInputs): boolean =>
  isFramedBlock(paragraph) ||
  (styles !== undefined &&
    hasStyleFrames(styles) &&
    resolveParagraphLayoutInputs(paragraph, width, styles).props.some(
      ({ localName }) => localName === 'framePr'
    ));

function* featuresOf(block: OoxmlElement, inputs: FeatureInputs): LayoutSteps<FeatureSet> {
  if (block.kind === 'paragraph') {
    const frames = isInFrame(block, inputs);
    const sectionMarks = paragraphSectionNode(block) !== undefined;
    if (!frames && !sectionMarks && !(paragraphContentFlags(block) & (DRAWING | NOTE))) return NONE;
    const { anchors, notes } = contentOf([block], inputs);
    return { ...NONE, anchors, frames, notes, sectionMarks, wraps: anchors || frames };
  }
  // Nobody can say what another block holds.
  if (block.kind !== 'table') return { ...NONE, anchors: true, wraps: true };
  const { width, styles, authors, compatibilityMode } = inputs;
  const mode = inputs.mode ?? DEFAULT_REVISION_DISPLAY_MODE;
  if (block.children.length >= LARGE_TABLE_CHILDREN)
    yield* prepareLargeTableStructures([block], width, styles, mode, authors, compatibilityMode);
  const float = readTableStructure(
    block,
    width,
    0,
    styles,
    mode,
    authors,
    compatibilityMode
  )?.float;
  const { anchors, notes } = contentOf(paragraphsOfTable(block), inputs);
  return {
    anchors,
    frames: false,
    floatingTables: float !== undefined,
    notes,
    sectionMarks: false,
    // An inline vertical position leaves the table between its neighbours.
    wraps: anchors || (float !== undefined && float.ySpec !== 'inline'),
  };
}

interface Counted {
  readonly bodies: readonly OoxmlElement[];
  /** For each block, so that the counts can lose a block without reading it again. */
  readonly sets: readonly FeatureSet[];
  readonly inputs: FeatureInputs;
  readonly features: SectionFeatures;
}

const counted = new WeakMap<LayoutSession, Counted>();

function add(
  features: SectionFeatures,
  sets: readonly FeatureSet[],
  sign: 1 | -1
): SectionFeatures {
  const next = { ...features };
  for (const set of sets)
    if (set !== NONE)
      for (const name of Object.keys(next) as Feature[]) if (set[name]) next[name] += sign;
  return next;
}

const NO_FEATURES: SectionFeatures = {
  anchors: 0,
  frames: 0,
  floatingTables: 0,
  notes: 0,
  sectionMarks: 0,
  wraps: 0,
};

/**
 * The features of the blocks. The session of the section keeps them for the next pass.
 *
 * `contentWidth` is the width of the text area.
 */
export function* sectionFeatures(
  bodies: readonly OoxmlElement[],
  options: BlockLayoutOptions,
  contentWidth: number
): LayoutSteps<SectionFeatures> {
  const inputs = featureInputs(options, contentWidth);
  const found = options.session && counted.get(options.session);
  const known = found && sameInputs(found.inputs, inputs) ? found : undefined;
  if (known?.bodies === bodies) return known.features;
  const run = changedRun(known?.bodies ?? [], bodies);
  const changed: FeatureSet[] = [];
  for (let at = run.from; at < run.after; at += 1) {
    if (changed.length > 0 && changed.length % 128 === 0) yield;
    changed.push(yield* featuresOf(bodies[at]!, inputs));
  }
  const old = known?.sets ?? [];
  let features = known?.features ?? NO_FEATURES;
  features = add(features, old.slice(run.from, run.before), -1);
  features = add(features, changed, 1);
  const sets = [...old.slice(0, run.from), ...changed, ...old.slice(run.before)];
  if (options.session) counted.set(options.session, { bodies, sets, inputs, features });
  return features;
}

const laidUnderZones = new WeakSet<LayoutSession>();

/**
 * Whether something in the section can take room from its text. The pass after the last such
 * block has left still answers yes: the pages of the session stand under its zones.
 */
export function* sectionWraps(
  bodies: readonly OoxmlElement[],
  options: BlockLayoutOptions,
  contentWidth: number
): LayoutSteps<boolean> {
  const { styleCascade: styles, session } = options;
  const { wraps } = yield* sectionFeatures(bodies, options, contentWidth);
  const now = wraps > 0 || (styles !== undefined && hasStyleFrames(styles));
  const before = session !== undefined && laidUnderZones.has(session);
  if (session) {
    if (now) laidUnderZones.add(session);
    else laidUnderZones.delete(session);
  }
  return now || before;
}
