// The paragraph boxes that a section keeps from one layout to the next, and what they depend on.

import type { LayoutSession } from '../layout-session.ts';
import type { SectionPrepassInputs } from '../section-prepass-inputs.ts';
import { ParagraphBoxes, type ParagraphBoxInputs } from './paragraph-boxes.ts';

/** A pass begins over the section of `session`. A layout without a session keeps no boxes. */
export function enterSectionBoxes(
  session: LayoutSession | undefined,
  prepass: SectionPrepassInputs,
  epochsKnown: boolean,
  inputs: Omit<ParagraphBoxInputs, 'environment'>
): ParagraphBoxes {
  const boxes = session?.boxes ?? new ParagraphBoxes();
  if (session) session.boxes = boxes;
  const environment = boxEnvironment(
    prepass,
    inputs.context.options.inlineDrawingLayout !== undefined,
    inputs.cache,
    epochsKnown
  );
  boxes.enter({ ...inputs, environment });
  return boxes;
}

const names = new WeakMap<object, number>();
let lastName = 0;
let unknownPasses = 0;
/** A short name for an immutable table: another table has another name. */
function nameOf(table: object | undefined): number {
  if (!table) return 0;
  let name = names.get(table);
  if (name === undefined) names.set(table, (name = lastName += 1));
  return name;
}

/**
 * The environment of a section's boxes: the epochs that its prepass compares. What a block shows of
 * the drawings, links and references is in the environment of its own box (`block-tokens.ts`), as
 * is the room that the view keeps around it. Folds are not part of it: they move blocks and
 * change no box. Unless the epochs are `known`, nothing says that two passes have the same inputs.
 */
const boxEnvironment = (
  prepass: SectionPrepassInputs,
  drawingContext: boolean,
  cache: ParagraphBoxInputs['cache'],
  known: boolean
): string =>
  [
    known ? 0 : (unknownPasses += 1),
    prepass.producer,
    // A caller without a cache of its own gets another one with another measurer.
    nameOf(cache),
    // The line grid of the section, and how its mark ends.
    prepass.framePolicy,
    nameOf(prepass.styleCascade),
    nameOf(prepass.numberingIndex),
    // The epoch of all drawings, without its value: whether text is laid out with drawings.
    drawingContext,
    prepass.tocToken,
  ].join('\0');
