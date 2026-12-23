// The boxes of the body paragraphs of one section.
//
// A box follows from the paragraph's content node, its width and the environment, so the store is
// keyed by the node: an undo brings the old node back, and with it the old box. The flow and an
// update of one paragraph both take their lines here.
//
// Lines are large. The store holds them for the boxes made last; for every other box they come
// from the break cache, or are broken again. Profiles are small and stay with their node.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { blockReservationToken } from '../block-reservations.ts';
import { hidesEmptyLine } from '../body-paragraph-flow.ts';
import { anchoredDrawingAtomsInParagraph } from '../drawing-atom-walk.ts';
import type { ParagraphLayoutCache } from '../layout-cache.ts';
import { readOnlyBreakCache } from '../paragraph-cache-peek.ts';
import { storePendingLines } from '../paragraph-break-cache-store.ts';
import { breakPreparedParagraph, noteMeasuredParagraph } from '../paragraph-break-request.ts';
import { linesAfterEdit } from '../paragraph-edit-reuse.ts';
import { repeatedParagraphLines } from '../paragraph-repeat.ts';
import { frozenLine, type PendingLine } from '../pending-line.ts';
import { listLayoutToken } from '../list-marker-reuse.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import type { BlockBox, BoxInput, BoxRead, ParagraphProfile } from './block-box.ts';
import { blockTokens } from './block-tokens.ts';
import {
  paragraphLinesRequest,
  type ParagraphLinesContext,
  type PreparedParagraph,
} from './paragraph-lines.ts';
import { ownMarkReferences } from './own-mark-references.ts';
import { paragraphProfile } from './paragraph-profile.ts';

export interface ParagraphBox extends BlockBox {
  readonly input: BoxInput;
  readonly profile: ParagraphProfile;
}

/** What the paragraphs of a section are laid out with in one pass. */
export interface ParagraphBoxInputs {
  readonly context: ParagraphLinesContext;
  readonly cache: ParagraphLayoutCache<readonly PendingLine[]> | undefined;
  readonly listItems: ReadonlyMap<string, ResolvedListItem> | undefined;
  /** Everything outside a paragraph that can change its lines, as one value to compare. */
  readonly environment: string;
}

/** The key of a prepared paragraph names its content, so a paragraph with other content has none. */
const NO_KEY = '';
const withContent = (entry: PreparedParagraph, paragraph: OoxmlElement): PreparedParagraph =>
  paragraph === entry.paragraph ? entry : { ...entry, paragraph, key: NO_KEY };

const NO_READS: readonly BoxRead[] = [];

function sameRead(left: BoxRead, right: BoxRead | undefined): boolean {
  if (left.kind === 'list-marker')
    return right?.kind === left.kind && left.shape === right.shape && left.roomPt === right.roomPt;
  return left === right;
}

const sameReads = (left: readonly BoxRead[], right: readonly BoxRead[]): boolean =>
  left.length === right.length && left.every((read, at) => sameRead(read, right[at]));

const sameInput = (left: BoxInput, right: BoxInput): boolean =>
  left.content === right.content &&
  left.widthPt === right.widthPt &&
  left.environment === right.environment;

/** Whether a paragraph was laid out as it is now, but for its text. Another room moves every line. */
const onlyTextDiffers = ({ input, reads }: ParagraphBox, now: BoxInput, its: readonly BoxRead[]) =>
  input.widthPt === now.widthPt && input.environment === now.environment && sameReads(reads, its);

/** Boxes with their lines at hand: the paragraph in work, and those around it. */
const HELD_LINES = 32;

export class ParagraphBoxes {
  private readonly boxes = new WeakMap<OoxmlElement, ParagraphBox>();
  private readonly lines = new Map<ParagraphBox, readonly PendingLine[]>();
  /** The last box of each paragraph whose lines are at hand, for its next text. */
  private readonly last = new Map<string, ParagraphBox>();
  private current: ParagraphBoxInputs | null = null;

  /** A pass begins. Boxes from another environment are made again when somebody asks. */
  enter(inputs: ParagraphBoxInputs): void {
    this.current = inputs;
  }

  get inputs(): ParagraphBoxInputs {
    if (!this.current) throw new Error('No pass has entered this section');
    return this.current;
  }

  /**
   * The box of a prepared paragraph, or of `content` in its place: the same paragraph with other
   * text. `before` is a box of that paragraph, whose lines around the edit stay; without it, the
   * last box is.
   */
  boxOf(found: PreparedParagraph, content?: OoxmlElement, before?: ParagraphBox): ParagraphBox {
    const { context } = this.inputs;
    const entry = content ? withContent(found, content) : found;
    const { paragraph } = entry;
    const input: BoxInput = {
      block: paragraph.id,
      content: paragraph,
      widthPt: entry.available,
      environment: this.environmentOf(paragraph),
    };
    const listItem = this.listItemOf(entry);
    const reads = this.markerReads(entry, listItem);
    const known = this.boxes.get(paragraph);
    if (known && sameInput(known.input, input) && sameReads(known.reads, reads)) return known;

    const { options, styleCascade } = context;
    const drawings = options.inlineDrawingLayout;
    const last = before ?? this.last.get(input.block);
    const lines = this.breakLines(entry, last && onlyTextDiffers(last, input, reads) ? last : undefined);
    const box: ParagraphBox = {
      input,
      reads,
      profile: paragraphProfile(lines, {
        entry,
        styleCascade,
        listItem,
        lineUnitPt: options.paragraphLineUnitPt,
        anchors: drawings
          ? anchoredDrawingAtomsInParagraph(paragraph, drawings).map(({ atomId }) => atomId)
          : [],
        ownMarks: ownMarkReferences(paragraph, context.displayMode, context.authorFilter).get(
          paragraph.id
        ),
      }),
    };
    this.boxes.set(paragraph, box);
    this.hold(box, lines);
    return box;
  }

  /** The lines of a box that {@link boxOf} gave for `entry`. */
  linesOf(box: ParagraphBox, entry: PreparedParagraph): readonly PendingLine[] {
    const held = this.lines.get(box);
    if (held) return held;
    const lines = this.breakLines(withContent(entry, box.input.content as OoxmlElement));
    this.hold(box, lines);
    return lines;
  }

  /** Lines at hand for a paragraph that stands clear of floats. The flow asks before it breaks. */
  linesAtHand(entry: PreparedParagraph): readonly PendingLine[] | undefined {
    const box = this.boxes.get(entry.paragraph);
    if (
      !box ||
      box.input.widthPt !== entry.available ||
      box.input.environment !== this.environmentOf(entry.paragraph) ||
      !sameReads(box.reads, this.markerReads(entry, this.listItemOf(entry)))
    )
      return undefined;
    return this.lines.get(box);
  }

  private breakLines(entry: PreparedParagraph, before?: ParagraphBox): readonly PendingLine[] {
    const { context, cache: shared } = this.inputs;
    // The key of a paragraph does not say that its line is hidden.
    const cache = hidesEmptyLine(entry.paragraph.id, context.options) ? undefined : shared;
    const cached = entry.key === NO_KEY ? undefined : readOnlyBreakCache(cache)?.get(entry.key);
    if (cached) return cached;
    const request = paragraphLinesRequest(context, entry);
    const above = before && this.lines.get(before);
    const breakRequest = (from: typeof request): readonly PendingLine[] =>
      breakPreparedParagraph({ ...from, cache: undefined, cacheKey: null });
    const edited =
      above && linesAfterEdit(before.input.content as OoxmlElement, above, request, breakRequest);
    // The lines of a paragraph as it was prepared stay in the cache, for a later pass and for
    // other paragraphs with the same content.
    if (edited) {
      noteMeasuredParagraph(entry.paragraph.id);
      if (entry.key !== NO_KEY) cache?.set(entry.key, edited);
      return edited;
    }
    const repeated =
      cache && entry.key !== NO_KEY ? repeatedParagraphLines(cache, entry.key, request) : undefined;
    if (repeated) {
      cache!.set(entry.key, repeated);
      return repeated;
    }
    noteMeasuredParagraph(entry.paragraph.id);
    const lines = breakRequest(request);
    return cache && entry.key !== NO_KEY
      ? storePendingLines(cache, entry.key, lines)
      : lines.map(frozenLine);
  }

  private hold(box: ParagraphBox, lines: readonly PendingLine[]): void {
    this.lines.delete(box);
    this.lines.set(box, lines);
    this.last.set(box.input.block, box);
    if (this.lines.size <= HELD_LINES) return;
    const oldest = this.lines.keys().next().value!;
    this.lines.delete(oldest);
    if (this.last.get(oldest.input.block) === oldest) this.last.delete(oldest.input.block);
  }

  /** The environment of the section, what this paragraph shows of the rest, and its room. */
  private environmentOf(paragraph: OoxmlElement): string {
    const {
      context: { options, refFields },
      environment,
    } = this.inputs;
    return (
      environment +
      blockTokens(paragraph, options, refFields) +
      blockReservationToken(options.blockReservations, paragraph.id)
    );
  }

  private listItemOf(entry: PreparedParagraph): ResolvedListItem | undefined {
    return this.inputs.listItems?.get(entry.paragraph.id) ?? entry.listItem;
  }

  private markerReads(
    entry: PreparedParagraph,
    item: ResolvedListItem | undefined
  ): readonly BoxRead[] {
    if (!item) return NO_READS;
    const { firstLineOffset } = this.inputs.context.firstLineSlotOf(entry);
    return [
      {
        kind: 'list-marker',
        shape: listLayoutToken(item, this.inputs.listItems),
        roomPt: firstLineOffset,
      },
    ];
  }
}
