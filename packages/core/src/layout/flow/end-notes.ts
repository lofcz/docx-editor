// Endnotes, and footnotes that stand at the end of a section or of the document, as blocks of the
// flow (`w:endnotePr/w:pos`, CT_EdnPos, ECMA-376 Part 1, 17.11.22).
//
// They follow the text as a section of their own that shares its sheet: one column over the whole
// width, a separator first, then the paragraphs of the notes. Pages end in them by the rules of
// every paragraph, and a long run goes on over the pages like text. A page that starts inside
// the run keeps the room of the continuation separator at its top (`endNoteTop`).

import { formatNoteScopeId, parseNoteScopeId } from '../../store/package/note-nodes.ts';
import type { ParagraphProfile } from '../boxes/block-box.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import { footnotePropsFor } from '../note-marks.ts';
import type { PageRefHit } from '../note-ref-hit.ts';
import { endnotePropsFor } from '../section-endnotes.ts';
import { blocksWithNoteMarks, marksIn, type NoteMarks } from '../note-mark-projection.ts';
import { instanceParts, noteInstance, type NoteMarkContext } from '../note-projection.ts';
import type { NoteBox } from '../boxes/note-boxes.ts';
import { paragraphKeeps } from '../pagination-keeps.ts';
import type {
  BlockFragmentRecord,
  LayoutBox,
  NoteAreaRecord,
  NoteStoryRecord,
} from '../semantic-records.ts';
import type { FlowPlace } from './flow-token.ts';
import type { FlowBlock, PlacedBox, SectionFlow } from './page-filler.ts';
import { plainBox, plainParagraph } from './plain-block.ts';
import { separatorRecord, type NotesPage, type NoteStories } from './note-stories.ts';

/** The notes that stand together at the end of a section or of the document. */
export interface EndNoteRun {
  /** The flow section of the run. */
  readonly id: string;
  /** The section whose sheets it goes on. */
  readonly after: string;
  readonly placement: 'sectEnd' | 'docEnd';
  /** The names of its notes (`noteInstance`): each reference has a note of its own. */
  readonly notes: readonly string[];
}

export const endNoteRunId = (after: string, placement: EndNoteRun['placement']): string =>
  `${placement}-notes:${after}`;
export const isEndNoteRun = (section: string): boolean => /^(sectEnd|docEnd)-notes:/.test(section);

/**
 * The runs of a document, those of sections first: every endnote, and the footnotes whose section
 * puts them at an end too (`w:footnotePr/w:pos`, CT_FtnPos, 17.11.21). In a run, notes stand in
 * the order of their references, and a note that several of them name stands there for each.
 * `marks` are those of the document, and `sections` the flow sections that have pages, by the number
 * of the section in the document.
 */
export function endNoteRuns(
  hits: readonly PageRefHit[],
  input: NotesLayoutInput,
  { repeats }: NoteMarkContext,
  sections: ReadonlyMap<number, string>
): readonly EndNoteRun[] {
  const last = [...sections.values()].at(-1);
  if (last === undefined) return [];
  const runs = new Map<string, EndNoteRun & { readonly notes: string[] }>();
  for (const { noteKind, noteId, nodeId, sectionIndex, customMarkFollows } of hits) {
    const { pos } =
      noteKind === 'footnote'
        ? footnotePropsFor(input, sectionIndex)
        : endnotePropsFor(input, sectionIndex);
    if (pos !== 'sectEnd' && pos !== 'docEnd') continue;
    const after = pos === 'sectEnd' ? (sections.get(sectionIndex) ?? last) : last;
    const id = endNoteRunId(after, pos);
    let run = runs.get(id);
    if (!run) runs.set(id, (run = { id, after, placement: pos, notes: [] }));
    const isCopy = nodeId !== undefined && (customMarkFollows || repeats?.has(nodeId) === true);
    run.notes.push(noteInstance(formatNoteScopeId(noteKind, noteId), isCopy ? nodeId : undefined));
  }
  const isLast = ({ placement }: EndNoteRun): number => (placement === 'docEnd' ? 1 : 0);
  return [...runs.values()].sort((left, right) => isLast(left) - isLast(right));
}

const SEPARATOR = 'separator';
const blockId = (run: string, note: string, block: string): string => `${run}/${note}/${block}`;

/** A table of a note stands on one page, as one line. */
function profileOf(fragment: BlockFragmentRecord): ParagraphProfile {
  const { box } = fragment;
  if (fragment.kind !== 'paragraph' || fragment.lines.length === 0)
    return plainParagraph([0, 1], [box.height], {});
  const { lines, props } = fragment;
  // Borders and the space before belong to the lines beside them, and the space after does not.
  const bottom = box.y + box.height - fragment.spacing.after;
  const tops = lines.map((line, at) => (at === 0 ? box.y : line.box.y));
  const heights = tops.map((top, at) => (tops[at + 1] ?? bottom) - top);
  const offsets = [...lines.map(({ range }) => range.start), lines[lines.length - 1]!.range.end];
  return plainParagraph(offsets, heights, paragraphKeeps(props));
}

const blockOf = (fragment: BlockFragmentRecord): string =>
  fragment.kind === 'paragraph' ? fragment.paragraphId : fragment.id;

interface NoteBlocks {
  readonly blocks: readonly Pick<FlowBlock, 'id' | 'box' | 'space'>[];
  readonly run: string;
}

export class EndNotes {
  private readonly made = new WeakMap<NoteBox, NoteBlocks>();
  private readonly runs = new Map<string, readonly FlowBlock[]>();

  constructor(private readonly stories: NoteStories) {}

  /** The run as blocks. The same notes at the same width are the same blocks. */
  blocksOf({ id, notes: names }: EndNoteRun, page: NotesPage): readonly FlowBlock[] {
    const { flowHeight } = this.stories.separator('separator', 'endnote', page);
    const separator = {
      id: `${id}/${SEPARATOR}`,
      // The first line of a note stands with the separator above it.
      box: plainBox(this, plainParagraph([0, 1], [flowHeight], { keepNext: true }), page.width),
      space: { before: 0, after: 0 },
    };
    const notes = names.flatMap((name) => {
      const box = this.stories.boxOf(name, page);
      return box ? this.noteBlocks(id, box, page.width) : [];
    });
    if (notes.length === 0) return [];
    const all = [separator, ...notes];
    const known = this.runs.get(id) ?? [];
    const blocks = all.map((block, at): FlowBlock => {
      const [opensSection, closesSection] = [at === 0, at === all.length - 1];
      const old = known[at];
      return old &&
        (old.box === block.box || (at === 0 && old.box.input.widthPt === page.width)) &&
        old.id === block.id &&
        old.closesSection === closesSection
        ? old
        : { ...block, section: id, opensSection, closesSection };
    });
    this.runs.set(id, blocks);
    return blocks;
  }

  private noteBlocks(run: string, note: NoteBox, width: number): NoteBlocks['blocks'] {
    const known = this.made.get(note);
    if (known?.run === run) return known.blocks;
    let bottom = 0;
    const { blocks: fragments } = note;
    const blocks = fragments.map((fragment, at) => {
      const { y, height } = fragment.box;
      const before = Math.max(0, y - bottom);
      bottom = y + height;
      const isLast = at === fragments.length - 1;
      return {
        id: blockId(run, note.scope, blockOf(fragment)),
        box: plainBox(fragment, profileOf(fragment), width),
        space: {
          before,
          after:
            (fragment.kind === 'paragraph' ? fragment.spacing.after : 0) +
            (isLast ? Math.max(0, note.height - bottom) : 0),
        },
      };
    });
    this.made.set(note, { blocks, run });
    return blocks;
  }

  /** The room that a page keeps above notes that go on from the page before. */
  topOf(page: NotesPage): number {
    return this.stories.separator('continuationSeparator', 'endnote', page).flowHeight;
  }

  /**
   * The records of the notes that a page holds, from its placed blocks. `contentBox` is the text
   * area on the sheet, and `shift` the room that the page keeps above it (`topOf`).
   */
  record(
    placed: readonly PlacedBox[],
    blockAt: (id: string) => FlowBlock,
    runs: ReadonlyMap<string, EndNoteRun>,
    page: NotesPage,
    contentBox: LayoutBox,
    shift: number,
    /** Numbers that restart on the page of their reference (`page-note-marks.ts`). */
    marks: NoteMarks = new Map()
  ): NoteAreaRecord | null {
    const { x, y, width } = contentBox;
    const notes: NoteStoryRecord[] = [];
    const separators: NonNullable<NoteAreaRecord['separator']>[] = [];
    let placement: EndNoteRun['placement'] | null = null;
    let [top, bottom] = [Infinity, 0];
    const parts = placed.filter(({ block }) => isEndNoteRun(blockAt(block).section));
    if (parts.length === 0) return null;
    const rule = (kind: 'separator' | 'continuationSeparator', at: number): void => {
      const laid = this.stories.separator(kind, 'endnote', page);
      separators.push(separatorRecord(laid, x, y + at, width));
      top = Math.min(top, at);
      bottom = Math.max(bottom, at + laid.flowHeight);
    };
    if (shift > 0) rule('continuationSeparator', 0);
    for (let at = 0; at < parts.length;) {
      const part = parts[at]!;
      const { section } = blockAt(part.block);
      placement ??= runs.get(section)!.placement;
      if (part.block === `${section}/${SEPARATOR}`) {
        rule('separator', shift + part.y);
        at += 1;
        continue;
      }
      const name = runs
        .get(section)!
        .notes.find((own) => part.block.startsWith(blockId(section, own, '')))!;
      const { scopeId } = instanceParts(name);
      const prefix = blockId(section, name, '');
      let last = at;
      while (parts[last + 1]?.block.startsWith(prefix)) last += 1;
      const box = this.stories.boxOf(name, page)!;
      const names = box.blocks.map(blockOf);
      const inNote = ({ block, offset }: FlowPlace): FlowPlace => ({
        block: block.slice(prefix.length),
        offset,
      });
      const place = inNote(part.from);
      const opens = place.block === names[0] && place.offset === startOf(box.blocks[0]!);
      const from = opens ? null : place;
      const end = parts[last]!;
      const next = box.blocks[names.indexOf(end.block.slice(prefix.length)) + 1];
      const to = end.to
        ? inNote(end.to)
        : next
          ? { block: blockOf(next), offset: startOf(next) }
          : null;
      const fragments = box.fragments(from, to);
      const height = to
        ? fragments.reduce((low, { box: own }) => Math.max(low, own.y + own.height), 0)
        : box.heightFrom(from);
      const noteTop = shift + part.y;
      notes.push({
        ...parseNoteScopeId(scopeId)!,
        scopeId,
        mark: opens ? (marks.get(name) ?? this.stories.markOf(name)) : null,
        ...(opens ? {} : { continuation: true as const }),
        box: { x, y: y + noteTop, width, height },
        fragments: blocksWithNoteMarks(fragments, marksIn(name, marks)),
      });
      top = Math.min(top, noteTop);
      bottom = Math.max(bottom, noteTop + height);
      at = last + 1;
    }
    const [separator, ...laterSeparators] = separators;
    return {
      kind: 'endnotes',
      placement: placement!,
      // The space after the last note can reach into the bottom margin.
      box: { x, y: y + top, width, height: Math.min(bottom, page.height) - top },
      ...(separator ? { separator } : {}),
      ...(laterSeparators.length > 0 ? { laterSeparators } : {}),
      notes,
    };
  }
}

const startOf = (fragment: BlockFragmentRecord): number =>
  fragment.kind === 'paragraph' ? fragment.range.start : 0;

/** A run shares the sheet of its section, in one column over the width of the text area. */
export const endNoteSection = (width: number, left: number): SectionFlow => ({
  columns: [{ x: 0, width }],
  separator: false,
  left,
  sharesSheet: true,
  balances: false,
  waitsForNotes: true,
});
