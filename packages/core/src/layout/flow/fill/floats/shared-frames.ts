// The paragraphs and the tables of one text frame (`w:framePr`, CT_FramePr, ECMA-376 Part 1,
// 17.3.1.11).
//
// Neighbours with the same frame properties are one frame. A table belongs to the frame of its
// cell paragraphs when it has no position of its own (`framed-table-float.ts`). The page places
// frames and positioned tables each at the corner of the frame. Here they come below each other.

import { tableTextFrame } from '../../../framed-table-float.ts';
import { clipFrameParagraph } from '../../../paragraph-frame-flow.ts';
import type { ParagraphFrame } from '../../../paragraph-frame.ts';
import type { PreparedBlock } from '../../../section-prepass-types.ts';
import type {
  LayoutBox,
  ParagraphFragmentRecord,
  TableFragmentRecord,
} from '../../../semantic-records.ts';
import { shiftTableFragment } from '../../../table-fragment-finalize.ts';
import { translateBlocks } from '../../../translate-blocks.ts';

type Aside = ParagraphFragmentRecord | TableFragmentRecord;

/** A table, or paragraphs that follow each other and are placed as one frame already. */
interface Member {
  readonly frame: ParagraphFrame;
  readonly column: number;
  readonly box: LayoutBox;
  readonly fragments: Aside[];
  /** The place of its last block in the story. */
  last: number;
  height: number;
}

export interface FrameStory {
  positionOf(block: string): number;
  blockAt(position: number): PreparedBlock | undefined;
}

const nameOf = (aside: Aside): string =>
  aside.kind === 'table' ? aside.tableId : aside.paragraphId;

/** Paragraphs of one group are below each other already. */
const groupOf = (aside: Aside): string | undefined =>
  aside.kind === 'table' ? undefined : aside.positionedFrame?.groupId;

function frameOf(block: PreparedBlock | undefined): ParagraphFrame | undefined {
  const frame = block?.kind === 'table' ? tableTextFrame(block.table) : block?.frame;
  const isPlaced = frame && !frame.dropCapLines && !frame.yAlign && frame.verticalAnchor !== 'text';
  return isPlaced ? frame : undefined;
}

/** Below its last line: a paragraph that is clipped has the box of the whole frame. */
function bottomOf(aside: Aside): number {
  const line = aside.kind === 'paragraph' && aside.clipToBox ? aside.lines.at(-1) : undefined;
  const { y, height } = line?.box ?? aside.box;
  return y + height;
}

/** The members of each frame, in the order of the story. */
function framesOf(asides: readonly Aside[], story: FrameStory): readonly (readonly Member[])[] {
  const frames: Member[][] = [];
  const placed = asides
    .map((aside) => ({ aside, at: story.positionOf(nameOf(aside)) }))
    .sort((one, other) => one.at - other.at);
  for (const { aside, at } of placed) {
    const frame = frameOf(story.blockAt(at));
    const position = aside.kind === 'table' ? aside.floatingWrap : aside.positionedFrame;
    if (!frame || !position) continue;
    const box = aside.kind === 'table' ? aside.box : aside.positionedFrame!.box;
    const column = position.columnIndex;
    const height = bottomOf(aside) - box.y;
    const own = frames.at(-1);
    const above = own?.at(-1);
    const joins =
      above !== undefined &&
      above.last + 1 === at &&
      above.frame.token === frame.token &&
      above.column === column &&
      Math.abs(above.box.y - box.y) < 0.001;
    if (joins && groupOf(aside) !== undefined && groupOf(aside) === groupOf(above.fragments[0]!)) {
      above.fragments.push(aside);
      above.last = at;
      above.height = Math.max(above.height, height);
      continue;
    }
    const member = { frame, column, box, height, last: at, fragments: [aside] };
    if (joins) own!.push(member);
    else frames.push([member]);
  }
  return frames;
}

/**
 * The same frames and tables, with the members of a shared frame below each other. Null when no
 * frame holds both. `shiftAnchor` moves the drawings that a paragraph has put on the page.
 */
export function withSharedFrames(
  asides: readonly Aside[],
  story: FrameStory,
  shiftAnchor: (paragraph: string, dy: number) => void
): { readonly asides: readonly Aside[]; readonly tables: ReadonlySet<string> } | null {
  const moved = new Map<Aside, Aside>();
  const tables = new Set<string>();
  for (const members of framesOf(asides, story)) {
    const paragraphs = members
      .flatMap(({ fragments }) => fragments)
      .flatMap((one) => (one.kind === 'paragraph' ? one : []));
    const first = paragraphs[0]?.positionedFrame;
    if (!first || members.every(({ fragments: [one] }) => one!.kind === 'paragraph')) continue;
    const { frame } = members[0]!;
    const content = members.reduce((total, { height }) => total + height, 0);
    const width = Math.max(...members.map(({ box }) => box.width));
    const positionedFrame = {
      ...first,
      sourceOrder: story.positionOf(nameOf(members[0]!.fragments[0]!)),
      box: {
        ...first.box,
        width: frame.autoWidth ? width : first.box.width,
        height:
          frame.heightRule === 'exact' ? first.box.height : Math.max(content, first.box.height),
      },
    };
    let offset = 0;
    for (const { fragments, height } of members) {
      for (const aside of fragments) {
        if (aside.kind === 'table') {
          tables.add(aside.tableId);
          moved.set(aside, shiftTableFragment(aside, offset, shiftAnchor));
          continue;
        }
        const below = translateBlocks([aside], 0, offset)[0] as ParagraphFragmentRecord;
        shiftAnchor(aside.paragraphId, offset);
        moved.set(
          aside,
          aside.clipToBox
            ? clipFrameParagraph(below, positionedFrame)
            : { ...below, positionedFrame }
        );
      }
      offset += height;
    }
  }
  if (moved.size === 0) return null;
  return { asides: asides.map((aside) => moved.get(aside) ?? aside), tables };
}
