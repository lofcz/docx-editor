// Headers that show text of their page (`STYLEREF`, ECMA-376 Part 1, 17.16.5.59): the first or
// the last text in a style that the page holds, else the nearest one before the page, else the
// next one after it.
//
// The text is found from the page's own blocks outwards, so a page costs the way to the nearest
// such paragraph and not a walk through the story. It decides the page only where the header
// takes another height with it (`PageEnvironment.settle`).

import type { OoxmlElement } from '@docx-editor.dev/core/store';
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
import type { PageFurniture } from '../page-furniture-insets.ts';
import { walkStoryParagraphs } from '../story-paragraph-walk.ts';
import type { StyleCascadeTable } from '../style-cascade.ts';
import { isEndNoteRun } from './end-notes.ts';
import type { FlowBlock, PlacedBox } from './page-filler.ts';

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

/** Text longer than this keeps the result that the file holds. */
const MAX_VALUE = 4096;

export class RunningHeaders {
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
    return new RunningHeaders(queries, occurrenceSettings(styles, options, paragraphStyles));
  }

  /** What the fields show on a page with these parts of blocks. */
  valuesOn(placed: readonly PlacedBox[], story: RunningStory): RunningValues {
    const values = new Map<string, string>();
    const [first, last] = [placed[0], placed[placed.length - 1]];
    if (!first || !last) return values;
    const from = story.positionOf(first.block);
    const to = story.positionOf(last.block);
    const parts = new Map<string, PlacedBox>([
      [last.block, last],
      [first.block, first],
    ]);
    const here = this.occurrencesBetween(story, from, to).filter((occurrence) =>
      standsIn(occurrence, parts.get(occurrence.paragraphId), last)
    );
    for (const { field, style } of this.queries) {
      const own = here.filter((occurrence) => occurrence.style === style);
      const occurrence =
        (field.last ? own[own.length - 1] : own[0]) ??
        this.nearest(story, style, from, -1, (one) => endsBefore(one, first)) ??
        this.nearest(story, style, to, 1, (one) => !endsBefore(one, first));
      const text = occurrence && occurrenceValue(occurrence, field, story.listItems);
      if (text === null || text === undefined) continue;
      const value = formatRefText(text, field.textCase);
      if (value.length <= MAX_VALUE) values.set(field.key, value);
    }
    return values;
  }

  /**
   * The last block whose pages an edit of `[from, to)` can reach through a header: up to the
   * next text in each style, when the edited blocks hold or held one. Null: no page further on.
   */
  reach(
    before: readonly FlowBlock[],
    after: readonly FlowBlock[],
    story: RunningStory,
    to: number
  ): number | null {
    const textOf = (blocks: readonly FlowBlock[], style: string): string =>
      JSON.stringify(
        blocks.flatMap((block) =>
          this.occurrencesOf(block)
            .filter((occurrence) => occurrence.style === style)
            .map(({ text }) => text)
        )
      );
    let end: number | null = null;
    for (const { style } of this.queries) {
      if (textOf(before, style) === textOf(after, style)) continue;
      let at = to;
      for (let block = story.blockAt(at); block; block = story.blockAt((at += 1)))
        if (this.occurrencesOf(block).some((occurrence) => occurrence.style === style)) break;
      end = Math.max(end ?? 0, at);
    }
    return end;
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

  private occurrencesBetween(story: RunningStory, from: number, to: number): readonly Occurrence[] {
    const found: Occurrence[] = [];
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
    counts: (occurrence: Occurrence) => boolean
  ): Occurrence | undefined {
    for (let at = from; ; at += step) {
      const block = story.blockAt(at);
      if (!block) return undefined;
      const found = this.occurrencesOf(block).filter(
        (occurrence) => occurrence.style === style && (at !== from || counts(occurrence))
      );
      if (found.length > 0) return step > 0 ? found[0] : found[found.length - 1];
    }
  }

  private occurrencesOf({ box, section }: FlowBlock): readonly Occurrence[] {
    if (isEndNoteRun(section)) return [];
    const content = box.input.content as OoxmlElement;
    if (content.kind === 'paragraph') return paragraphOccurrences(content, this.settings);
    return [...walkStoryParagraphs([content])].flatMap((paragraph) =>
      paragraphOccurrences(paragraph, this.settings)
    );
  }
}

const fieldsByRoot = new WeakMap<object, readonly CharacterStyleField[]>();
function fieldsOf(root: OoxmlElement): readonly CharacterStyleField[] {
  let fields = fieldsByRoot.get(root);
  if (!fields) fieldsByRoot.set(root, (fields = characterStyleFields(root)));
  return fields;
}

/** The first or the last paragraph of a page can stand on it in part. */
function standsIn(
  { start, end }: Occurrence,
  part: PlacedBox | undefined,
  last: PlacedBox
): boolean {
  if (!part) return true;
  const to = part.block === last.block ? last.to : part.to;
  if (start === end) return true;
  return end > part.from.offset && (to === null || start < to.offset);
}

/** Of the block that the page starts in: an earlier page holds all of it. */
const endsBefore = ({ paragraphId, end }: Occurrence, first: PlacedBox): boolean =>
  paragraphId === first.block && end <= first.from.offset;
