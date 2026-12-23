// The boxes that one section of the old driver keeps between its passes, and what they depend on.

import type { LayoutSession } from '../layout-session.ts';
import type { SectionPrepassInputs } from '../section-prepass-inputs.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { ParagraphBoxes, type ParagraphBoxInputs } from './paragraph-boxes.ts';

export interface SectionBoxes {
  readonly paragraphs: ParagraphBoxes;
  readonly columns: number;
  /** The left edge of the first column. */
  readonly columnX: number;
  /** What a table row is placed with, from the last pass that placed any block. */
  readonly tables?: { readonly environment: string; readonly deps: TableFlowDeps };
}

type SectionInputs = Omit<ParagraphBoxInputs, 'environment'> & {
  readonly columns: { readonly count: number; readonly lefts: readonly number[] };
};

/** A pass begins over the section of `session`. A layout without a session keeps no boxes. */
export function enterSectionBoxes(
  session: LayoutSession | undefined,
  prepass: SectionPrepassInputs,
  epochsKnown: boolean,
  { columns, ...inputs }: SectionInputs
): ParagraphBoxes {
  const paragraphs = session?.boxes?.paragraphs ?? new ParagraphBoxes();
  const environment = boxEnvironment(
    prepass,
    inputs.context.options.inlineDrawingLayout !== undefined,
    inputs.cache,
    epochsKnown
  );
  paragraphs.enter({ ...inputs, environment });
  // A pass that finds nothing changed ends before it makes the inputs of tables.
  const tables = session?.boxes?.tables;
  if (session)
    session.boxes = {
      paragraphs,
      columns: columns.count,
      columnX: columns.lefts[0]!,
      ...(tables?.environment === environment ? { tables } : {}),
    };
  return paragraphs;
}

/** Keeps what the pass places table rows with (`tableInputsOf`). */
export function keepTableInputs(session: LayoutSession | undefined, deps: TableFlowDeps): void {
  if (!session?.boxes) return;
  const { environment } = session.boxes.paragraphs.inputs;
  session.boxes = { ...session.boxes, tables: { environment, deps } };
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
