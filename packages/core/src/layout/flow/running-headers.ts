// Headers that show text of their page (`STYLEREF`, ECMA-376 Part 1, 17.16.5.59): the first or
// the last text in a style that the page holds, else the nearest one before the page, else the
// next one after it.
//
// A page looks among its own blocks, then for the nearest place before or after it in a list that
// each version of the story makes once. It decides the page only where the header
// takes another height with it (`PageEnvironment.settle`).

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { currentFieldResultsMode } from '../../store/package/field-result-mode.ts';
import {
  occurrenceSettings,
  occurrenceValue,
  paragraphOccurrences,
  styleNamed,
  type Occurrence,
  type OccurrenceSettings,
} from '../character-style-index.ts';
import { characterStyleFields, type CharacterStyleField } from '../field-character-style.ts';
import type { FieldPageContext } from '../field-page-furniture.ts';
import { formatRefText } from '../field-ref-format.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import { mergeBoundariesOf } from '../merged-paragraph-ranges.ts';
import type { PageFurniture } from '../page-furniture-insets.ts';
import { walkStoryParagraphs } from '../story-paragraph-walk.ts';
import { paragraphMergeGroupOf } from '../story-roots.ts';
import type { StyleCascadeTable } from '../style-cascade.ts';
import { styleSeparatorMembersOf } from '../style-separator-group.ts';
import type { FlowBlock, PlacedBox } from './page-filler.ts';
import { isPlainBox } from './plain-block.ts';
import { tableHeldBefore, tableShows } from './table-text.ts';

/** The story as the headers read it. */
export interface RunningStory {
  blockAt(position: number): FlowBlock | undefined;
  positionOf(block: string): number;
  /** The number of a paragraph, for the switches that show it (`\\n`, `\\r`, `\\w`). */
  readonly listItems?: ReadonlyMap<string, ResolvedListItem>;
}

export type RunningValues = ReadonlyMap<string, string>;

interface Query {
  readonly field: CharacterStyleField;
  readonly style: string;
}

/** A text in the offsets of its block, or of its paragraph in a table. */
type BlockText = Occurrence & { readonly block: string };

/** Text longer than this keeps the result that the file holds. */
const MAX_VALUE = 4096;

export class RunningHeaders {
  private readonly texts = new WeakMap<FlowBlock['box'], readonly BlockText[]>();
  private readonly places = new WeakMap<RunningStory, ReadonlyMap<string, readonly number[]>>();

  private readonly fieldResults = currentFieldResultsMode();

  private constructor(
    private readonly queries: readonly Query[],
    private readonly settings: OccurrenceSettings
  ) {}

  /** Null when no header shows such text. */
  static of(
    furniture: readonly (PageFurniture | undefined)[],
    styles: StyleCascadeTable | undefined,
    options: OccurrenceSettings['options']
  ): RunningHeaders | null {
    if (!styles) return null;
    const fields = new Map<string, CharacterStyleField>();
    for (const own of furniture)
      for (const { part } of own?.headers.values() ?? [])
        for (const field of part ? fieldsOf(part.root) : []) fields.set(field.key, field);
    const queries = [...fields.values()].flatMap((field): Query[] => {
      const style = styleNamed(styles, field.name);
      // A number belongs to a paragraph: the runs of a character style have none.
      if (!style || (field.numberSwitch !== null && style.type !== 'paragraph')) return [];
      return [{ field, style: style.styleId }];
    });
    if (queries.length === 0) return null;
    const paragraphStyles = new Set(
      queries
        .map(({ style }) => style)
        .filter((style) => styles.styles.get(style)?.type === 'paragraph')
    );
    const settings = occurrenceSettings(styles, options, paragraphStyles);
    // The same fields with the same settings keep what is known of the blocks.
    const before = latest.get(styles);
    if (before?.asksFor(queries, settings)) return before;
    const own = new RunningHeaders(queries, settings);
    latest.set(styles, own);
    return own;
  }

  private asksFor(queries: readonly Query[], settings: OccurrenceSettings): boolean {
    const { options, paragraphStylesKey } = this.settings;
    return (
      this.fieldResults === currentFieldResultsMode() &&
      paragraphStylesKey === settings.paragraphStylesKey &&
      options.displayMode === settings.options.displayMode &&
      options.revisionAuthorFilter === settings.options.revisionAuthorFilter &&
      this.queries.length === queries.length &&
      this.queries.every(
        ({ field, style }, at) =>
          field.key === queries[at]!.field.key && style === queries[at]!.style
      )
    );
  }

  /** What the fields show on a page with these parts of blocks. */
  valuesOn(placed: readonly PlacedBox[], story: RunningStory): RunningValues {
    const values = new Map<string, string>();
    const [first, last] = [placed[0], placed[placed.length - 1]];
    if (!first || !last) return values;
    const from = story.positionOf(first.block);
    const to = story.positionOf(last.block);
    const here = this.occurrencesBetween(story, from, to).filter((occurrence) => {
      const parts = placed.filter(({ block }) => block === occurrence.block);
      return parts.length === 0 || parts.some((part) => shows(part, occurrence));
    });
    const before = (one: BlockText): boolean => endsBefore(one, first, story.blockAt(from));
    for (const { field, style } of this.queries) {
      const own = here.filter((occurrence) => occurrence.style === style);
      const occurrence =
        (field.last ? own[own.length - 1] : own[0]) ??
        this.nearest(story, style, from, -1, before) ??
        this.nearest(story, style, to, 1, (one) => !before(one));
      const text = occurrence && occurrenceValue(occurrence, field, story.listItems);
      if (text === null || text === undefined) continue;
      const value = formatRefText(text, field.textCase);
      if (value.length <= MAX_VALUE) values.set(field.key, value);
    }
    return values;
  }

  /** Whether these blocks hold the same texts for the headers, in the same order. */
  sameTexts(before: readonly FlowBlock[], after: readonly FlowBlock[]): boolean {
    const asked = new Set(this.queries.map(({ style }) => style));
    const textsOf = (blocks: readonly FlowBlock[]): readonly Occurrence[] =>
      blocks.flatMap((block) => this.occurrencesOf(block)).filter(({ style }) => asked.has(style));
    const [old, own] = [textsOf(before), textsOf(after)];
    return (
      old.length === own.length &&
      old.every(({ style, text }, at) => style === own[at]!.style && text === own[at]!.text)
    );
  }

  /** Whether a header can show text of one of these paragraphs. */
  read(paragraphs: readonly OoxmlElement[]): boolean {
    return paragraphs.some((paragraph) =>
      paragraphOccurrences(paragraph, this.settings).some((own) =>
        this.queries.some(({ style }) => style === own.style)
      )
    );
  }

  /** A header shows numbers of paragraphs, which an edit elsewhere can change. */
  get showsNumbers(): boolean {
    return this.queries.some(({ field }) => field.numberSwitch !== null);
  }

  /** The furniture of a section with the header text of one page. */
  furnitureWith(
    furniture: PageFurniture,
    values: RunningValues,
    context: FieldPageContext
  ): PageFurniture {
    const headers = new Map(
      [...furniture.headers].map(([variant, story]) => {
        if (!story.part || fieldsOf(story.part.root).length === 0) return [variant, story] as const;
        if (values.size === 0) return [variant, story] as const;
        return [
          variant,
          story.withPageContext({ ...context, characterStyleValues: values }),
        ] as const;
      })
    );
    return { ...furniture, headers };
  }

  private occurrencesBetween(story: RunningStory, from: number, to: number): readonly BlockText[] {
    const found: BlockText[] = [];
    for (let at = from; at <= to; at += 1) {
      const block = story.blockAt(at);
      if (block) found.push(...this.occurrencesOf(block));
    }
    return found;
  }

  private nearest(
    story: RunningStory,
    style: string,
    from: number,
    step: 1 | -1,
    counts: (occurrence: BlockText) => boolean
  ): BlockText | undefined {
    const places = this.placesOf(story).get(style) ?? [];
    let next = firstFrom(places, step > 0 ? from : from + 1) - (step > 0 ? 0 : 1);
    for (; next >= 0 && next < places.length; next += step) {
      const at = places[next]!;
      const found = this.occurrencesOf(story.blockAt(at)!).filter(
        (occurrence) => occurrence.style === style && (at !== from || counts(occurrence))
      );
      if (found.length > 0) return step > 0 ? found[0] : found[found.length - 1];
    }
    return undefined;
  }

  /** The blocks that hold text in each style, in order. */
  private placesOf(story: RunningStory): ReadonlyMap<string, readonly number[]> {
    const known = this.places.get(story);
    if (known) return known;
    const places = new Map(this.queries.map(({ style }) => [style, [] as number[]]));
    for (let at = 0, block = story.blockAt(0); block; block = story.blockAt((at += 1)))
      for (const { style } of this.occurrencesOf(block)) {
        const own = places.get(style);
        if (own && own[own.length - 1] !== at) own.push(at);
      }
    this.places.set(story, places);
    return places;
  }

  private occurrencesOf(block: FlowBlock): readonly BlockText[] {
    let texts = this.texts.get(block.box);
    if (!texts) this.texts.set(block.box, (texts = this.readOccurrences(block)));
    return texts;
  }

  private readOccurrences({ id, box }: FlowBlock): readonly BlockText[] {
    if (isPlainBox(box)) return [];
    const content = box.input.content as OoxmlElement;
    if (content.kind === 'paragraph')
      return joinedParagraphs(content).flatMap(({ paragraph, base }) =>
        paragraphOccurrences(paragraph, this.settings).map((own) => ({
          ...own,
          block: id,
          start: own.start + base,
          end: own.end + base,
        }))
      );
    // A cell that continues a vertical merge shows nothing (`w:vMerge`, 17.4.84).
    return walkStoryParagraphs([content], undefined, true).flatMap((paragraph) =>
      paragraphOccurrences(paragraph, this.settings).map((own) => ({ ...own, block: id }))
    );
  }
}

/**
 * The paragraphs that stand as one, because a mark between them is hidden or removed. Each has a
 * style and texts of its own. A field that goes over several paragraphs is read as a whole.
 */
function joinedParagraphs(
  paragraph: OoxmlElement
): readonly { readonly paragraph: OoxmlElement; readonly base: number }[] {
  const separated = styleSeparatorMembersOf(paragraph);
  if (separated) return separated;
  const group = paragraphMergeGroupOf(paragraph);
  if (!group || group.fieldCode) return [{ paragraph, base: 0 }];
  const { members } = mergeBoundariesOf(group);
  return group.members.map((member, at) => ({ paragraph: member, base: members[at]!.base }));
}

/** The last headers of a document, by its styles. */
const latest = new WeakMap<StyleCascadeTable, RunningHeaders>();

const fieldsByRoot = new WeakMap<object, readonly CharacterStyleField[]>();
function fieldsOf(root: OoxmlElement): readonly CharacterStyleField[] {
  let fields = fieldsByRoot.get(root);
  if (!fields) fieldsByRoot.set(root, (fields = characterStyleFields(root)));
  return fields;
}

/** The index of the first place that is not before `at`. */
function firstFrom(places: readonly number[], at: number): number {
  let [low, high] = [0, places.length];
  while (low < high) {
    const middle = (low + high) >> 1;
    if (places[middle]! < at) low = middle + 1;
    else high = middle;
  }
  return low;
}

/** Whether the part of a block shows any of the text. An empty text stands with its paragraph. */
function shows({ from, to, rows }: PlacedBox, text: BlockText): boolean {
  if (rows) return tableShows(rows, text);
  const { start, end } = text;
  return start === end || (end > from.offset && (to === null || start < to.offset));
}

/** Of the block that the page starts in: an earlier page holds all of the text. */
function endsBefore(text: BlockText, first: PlacedBox, block: FlowBlock | undefined): boolean {
  if (text.block !== first.block) return false;
  const { from, rows } = first;
  if (!rows || !block) return text.end <= from.offset;
  return tableHeldBefore(block.box.input.content as OoxmlElement, from, text);
}
