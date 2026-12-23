// The one line of a cell paragraph, with what it was placed from.
//
// A row is measured, probed and placed at the same width more than once
// (`single-cell-paragraph.ts`). A cell takes its line again only when a fresh placement would take
// the same break: the same paragraph, layout inputs and break inputs, no list item, no
// right-to-left text, no wrap zones, and no furniture that is drawn from the line box (borders,
// shading, markers, mark revisions).
//
// A record is keyed by the range object of its fragment. That object is made once for a placement
// and lives on in its copies, so a record never outlives them.

import type { OoxmlElement, OoxmlProperty } from '@docx-editor.dev/core/store';
import type { CellBreakKeyParts } from './cell-break-key.ts';
import { lineTiedToPlacement } from './paragraph-cache-width-reuse.ts';
import type { PendingLine } from './pending-line.ts';
import type { ParagraphFragmentRecord } from './semantic-records.ts';
import type { TableFlowDeps } from './semantic-table-layout.ts';
import type { ParagraphLayoutInputs } from './style-cascade.ts';

interface CellLine {
  /** The name in the break cache of the line. The entry there holds the line itself. */
  readonly key: string;
  readonly paragraph: OoxmlElement;
  readonly inputs: ParagraphLayoutInputs;
  readonly properties: readonly OoxmlProperty[];
  readonly parts: CellBreakKeyParts;
  /** Identities of the measurer, style cascade and author filter; see `identityOf`. */
  readonly measurer: number;
  readonly styleCascade: number;
  readonly compatibilityMode: TableFlowDeps['compatibilityMode'];
  readonly displayMode: TableFlowDeps['displayMode'];
  readonly revisionAuthorFilter: number;
  /** The vertical operands placement used; see `CellLineVertical`. */
  readonly vertical: CellLineVertical;
}

/**
 * The operands a complete, first-fragment cell paragraph placement added to its top, captured
 * where `placeCellParagraph` used them. None depends on where the row stands.
 */
interface CellLineVertical {
  readonly appliedBefore: number;
  readonly topExtent: number;
  readonly appliedAfter: number;
}

/**
 * A number per measurer, style cascade or author filter object. A record compares these instead
 * of holding the objects: a measurer reaches its font caches and, through them, whatever a layout
 * pass left on the stack, so a record that outlives its layout must not keep one alive.
 */
const identities = new WeakMap<object, number>();
let nextIdentity = 1;
function identityOf(value: object | undefined): number {
  if (value === undefined) return 0;
  let known = identities.get(value);
  if (known === undefined) identities.set(value, (known = nextIdentity++));
  return known;
}

const cellLines = new WeakMap<object, CellLine>();

/** What a paragraph shows that does not follow from the box of its line. */
const OWN_FIELDS = new Set([
  'kind',
  'id',
  'paragraphEnd',
  'paragraphId',
  'fragmentIndex',
  'range',
  'props',
  'styleId',
  'outlineLevel',
  'alignment',
  'spacing',
  'indent',
  'tabStops',
  'lines',
  'emptyParagraphStyle',
  'paragraphMarkSizePt',
  'box',
]);

/**
 * Remembers what a paragraph of one line was placed from, and answers whether it did. Called by cell
 * placement only for a paragraph that starts on this fragment, outside page wrap zones, with no
 * list item and left-to-right text. Nothing is remembered without a cache.
 */
export function rememberCellLine(
  fragment: ParagraphFragmentRecord,
  paragraph: OoxmlElement,
  lines: readonly PendingLine[],
  inputs: ParagraphLayoutInputs,
  properties: readonly OoxmlProperty[],
  parts: CellBreakKeyParts,
  deps: TableFlowDeps,
  key: string | undefined,
  vertical: CellLineVertical
): boolean {
  if (key === undefined || !deps.cache || lines.length !== 1 || fragment.lines.length !== 1)
    return false;
  const [line, pending] = [fragment.lines[0]!, lines[0]!];
  // Placed whole: no merge remap, no collapse, no placement ties.
  const placedWhole =
    line.range.start === pending.start &&
    line.range.end === pending.end &&
    line.box.height === pending.height &&
    !lineTiedToPlacement(pending);
  if (!placedWhole) return false;
  for (const field in fragment) if (!OWN_FIELDS.has(field)) return false;
  cellLines.set(fragment.range, {
    ...{ key, paragraph, inputs, properties, parts, vertical },
    measurer: identityOf(deps.measurer),
    styleCascade: identityOf(deps.styleCascade),
    compatibilityMode: deps.compatibilityMode,
    displayMode: deps.displayMode,
    revisionAuthorFilter: identityOf(deps.revisionAuthorFilter),
  });
  return true;
}

/** A complete line whose paragraph and measurement inputs have not changed. */
export function matchingCellLine(
  block: ParagraphFragmentRecord,
  paragraph: OoxmlElement,
  inputs: ParagraphLayoutInputs,
  deps: TableFlowDeps
): CellLine | undefined {
  const known = cellLines.get(block.range);
  return known &&
    known.paragraph === paragraph &&
    known.inputs === inputs &&
    known.measurer === identityOf(deps.measurer) &&
    known.styleCascade === identityOf(deps.styleCascade) &&
    known.compatibilityMode === deps.compatibilityMode &&
    known.displayMode === deps.displayMode &&
    known.revisionAuthorFilter === identityOf(deps.revisionAuthorFilter)
    ? known
    : undefined;
}
