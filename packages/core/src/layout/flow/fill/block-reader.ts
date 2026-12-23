// The blocks of one page, forward from the page's start, with a record of how far the filler
// looked. What it looked at decides whether an edit can change the page, so every read goes
// through here. A page with several columns reads a block again where the next column goes on.

import type { ParagraphProfile } from '../../boxes/block-box.ts';
import type { PageReads } from '../page-entry.ts';
import type { BlockCursor, FlowBlock } from '../page-filler.ts';

export class BlockReader implements BlockCursor {
  private readonly seen: FlowBlock[] = [];
  /** Where the current run of text started, and the current block: places in `seen`. */
  private first = 0;
  private at = -1;
  private atEnd = false;
  private readsBefore = false;
  /** The page sees no block from this place on (`page-fault.ts`). */
  private stop = Infinity;

  constructor(private readonly cursor: BlockCursor) {}

  /** The block before the start of the current run, or undefined where the story starts. */
  get before(): FlowBlock | undefined {
    return this.first === 0 ? this.storyBefore() : this.seen[this.first - 1];
  }

  get facts(): BlockCursor['facts'] {
    return this.cursor.facts;
  }

  peek(ahead: number): FlowBlock | undefined {
    const place = this.at + ahead;
    if (place < 0) return this.storyBefore();
    if (place >= this.stop) return undefined;
    while (place >= this.seen.length && !this.atEnd) {
      const block = this.cursor.next();
      if (block) this.seen.push(block);
      else this.atEnd = true;
    }
    return this.seen[place];
  }

  /** The block `ahead` places after the current one, and undefined where `section` ends. */
  peekIn(section: string, ahead: number): FlowBlock | undefined {
    const block = this.peek(ahead);
    return block?.section === section ? block : undefined;
  }

  next(): FlowBlock | undefined {
    const block = this.peek(1);
    if (block) this.at += 1;
    return block;
  }

  /** The block before the page. A page that starts inside a table does not ask for it. */
  private storyBefore(): FlowBlock | undefined {
    this.readsBefore = true;
    return this.cursor.before;
  }

  /** The place of the current block among those of the page, -1 before the first. */
  get place(): number {
    return this.at;
  }

  /** Lets the page end before the block at a place, or answers undefined where there is none. */
  stopAt(place: number): FlowBlock | undefined {
    this.stop = Infinity;
    this.at = -1;
    const block = this.peek(place + 1);
    this.stop = place;
    return block;
  }

  /** Start another run at a block that this page has read. */
  goTo(block: string): void {
    const place = this.seen.findIndex(({ id }) => id === block);
    if (place < 0) throw new Error(`The page has not read ${block}`);
    this.first = place;
    this.at = place - 1;
  }

  /** A page that saw the end of the story reads whatever comes there. */
  get reads(): PageReads {
    return {
      from:
        (this.readsBefore ? this.cursor.before : (this.seen[0] ?? this.cursor.before))?.id ?? null,
      to: this.atEnd ? null : (this.seen.at(-1)?.id ?? null),
    };
  }
}

export const paragraphOf = (block: FlowBlock | undefined): ParagraphProfile | undefined =>
  block?.box.profile.kind === 'paragraph' ? block.box.profile : undefined;

/** Whether the end of the block stays on the page where the next one starts. */
export function keepsWithNext(block: FlowBlock | undefined): boolean {
  const profile = block?.box.profile;
  if (profile?.kind !== 'table') return profile?.rules.keepNext ?? false;
  return profile.rows.get(profile.rows.size - 1)?.keepNext ?? false;
}
