// A small story with the hard rules of pagination: keeps, widows, notes that split and carry
// over, forced breaks, restarted numbers, and margins that differ on even and odd pages. The
// real filler must keep the same promises, so its tests can use the same edits and checks.

import {
  PersistentSequence,
  type Measure,
} from '../../../store/story-index/persistent-sequence.ts';
import { SequenceLocator } from '../../../store/story-index/sequence-locator.ts';
import type { FlowToken } from '../flow-token.ts';
import type { PageCounts, PageFill } from '../page-entry.ts';
import type { FlowSource } from '../page-flow.ts';

export interface ToyBlock {
  readonly id: string;
  readonly lines: readonly number[];
  readonly before: number;
  readonly after: number;
  readonly keepNext: boolean;
  readonly keepLines: boolean;
  readonly breakBefore: boolean;
  readonly restart?: number;
  /** The page after the one with this block shows this number. */
  readonly continuesAt?: number;
  /**
   * Starts on an odd page, by one way to count; a blank page fills the place before it. A block
   * that restarts the number does not read it.
   */
  readonly startsOdd?: keyof PageCounts;
  /** Line, and height of the note that it refers to. */
  readonly notes: readonly (readonly [number, number])[];
}
export type ToyContent = readonly string[];

const LINE = 14;
const SEPARATOR = 8;
const COUNT: Measure<ToyBlock, number> = { empty: 0, measure: () => 1, combine: (a, b) => a + b };

export function randomFrom(seed: number): (limit: number) => number {
  let state = seed;
  return (limit) => {
    state = (state * 1103515245 + 12345) & 0x7fffffff;
    return Math.floor((state / 0x7fffffff) * limit) % Math.max(1, limit);
  };
}

let made = 0;
/** `hard` stories hold long keep chains and notes that are taller than a page. */
export function toyBlock(random: (limit: number) => number, hard: boolean): ToyBlock {
  const count = 1 + random(random(10) === 0 ? 60 : 9);
  const share = (percent: number): boolean => random(100) < percent;
  const breakBefore = share(3);
  const restarts = breakBefore && share(30);
  const ways = restarts ? (['sequence', 'index'] as const) : (['number', 'sequence', 'index'] as const);
  return {
    id: `b${made++}`,
    lines: Array.from({ length: count }, () => (share(5) ? 28 : LINE)),
    before: random(3) * 6,
    after: random(3) * 5,
    keepNext: share(hard ? 45 : 8),
    keepLines: share(hard ? 30 : 5),
    breakBefore,
    ...(restarts ? { restart: 1 + random(6) } : {}),
    ...(share(2) ? { continuesAt: 1 + random(6) } : {}),
    ...(breakBefore && share(50) ? { startsOdd: ways[random(2)]! } : {}),
    notes: share(hard ? 35 : 8) ? [[random(count), LINE * (1 + random(hard ? 70 : 6))]] : [],
  };
}

export class ToySource implements FlowSource<ToyContent> {
  /** Pages filled by all sources, for work budgets. */
  static fills = 0;

  constructor(
    readonly blocks: PersistentSequence<ToyBlock, number>,
    private readonly locator: SequenceLocator<ToyBlock, number>,
    private readonly evenHeight: number
  ) {}

  static from(blocks: readonly ToyBlock[], evenHeight = 648): ToySource {
    const sequence = PersistentSequence.from(COUNT, blocks);
    return new ToySource(sequence, new SequenceLocator((block) => block.id), evenHeight);
  }

  replace(from: number, to: number, added: readonly ToyBlock[]): ToySource {
    // A locator per version, because the flow asks the version before as well.
    return new ToySource(
      this.blocks.splice(from, to, added),
      new SequenceLocator((block) => block.id),
      this.evenHeight
    );
  }

  get start(): FlowToken {
    return this.tokenAt(0);
  }

  tokenAt(position: number): FlowToken {
    const block = this.blocks.get(position);
    return {
      at: block ? { block: block.id, offset: 0 } : null,
      spaceAfter: 0,
      opensSection: false,
      notes: [],
      floats: [],
    };
  }

  positionOf(block: string): number {
    this.locator.adopt(this.blocks);
    return this.locator.indexOf(block);
  }

  compare(left: FlowToken, right: FlowToken): number {
    const place = (token: FlowToken): number =>
      token.at === null ? Infinity : this.positionOf(token.at.block);
    const [a, b] = [place(left), place(right)];
    return a === b ? (left.at?.offset ?? 0) - (right.at?.offset ?? 0) : a < b ? -1 : 1;
  }

  estimate(from: FlowToken, to: FlowToken | null): { pages: number; height: number } {
    const place = (token: FlowToken | null): number =>
      token?.at ? this.positionOf(token.at.block) : this.blocks.size;
    const pages = Math.max(1, Math.round((place(to) - place(from)) / 8));
    return { pages, height: pages * 700 };
  }

  fill(start: FlowToken, counts: PageCounts): PageFill<ToyContent> {
    ToySource.fills += 1;
    let at = start.at ? this.positionOf(start.at.block) : this.blocks.size;
    let line = start.at?.offset ?? 0;
    const opening = start.at && line === 0 ? this.blocks.get(at)! : undefined;
    const restart = opening?.restart;
    const parity: 0 | 1 = (restart ?? counts.number) & 1 ? 1 : 0;
    const by = start.blankBefore ? undefined : opening?.startsOdd;
    const odd: 0 | 1 = by && counts[by] & 1 ? 1 : 0;
    const read =
      by === 'number'
        ? { parity: odd }
        : by === 'sequence'
          ? { sequenceParity: odd }
          : { sheetParity: odd };
    const before = at > 0 ? this.blocks.get(at - 1)!.id : null;
    if (by && !odd && counts.index > 0)
      return {
        start,
        end: { ...start, blankBefore: true },
        environment: 'blank',
        reads: { from: before, to: opening!.id },
        height: 700,
        ...read,
        content: ['blank'],
      };
    const height = parity ? 648 : this.evenHeight;
    const content: string[] = [];
    // Carried notes come first. While text is left they leave room for two lines of it.
    let notesHeight = 0;
    const owed: FlowToken['notes'][number][] = [];
    const noteRoom = (used: number): number =>
      Math.floor((height - used - notesHeight - (notesHeight ? 0 : SEPARATOR)) / LINE) * LINE;
    const placeNote = (scope: string, total: number, done: number, used: number): void => {
      const take = owed.length ? 0 : Math.min(total - done, Math.max(0, noteRoom(used)));
      if (take > 0) {
        notesHeight += take + (notesHeight ? 0 : SEPARATOR);
        content.push(`note ${scope} ${done}-${done + take}`);
      }
      if (done + take < total)
        owed.push({
          scope,
          at: { block: scope, offset: done + take },
          opened: done + take > 0,
          node: ToySource,
        });
    };
    for (const note of start.notes)
      placeNote(note.scope, Number(note.scope.split(':')[1]), note.at!.offset, start.at ? 28 : 0);

    interface Break {
      readonly rank: number;
      readonly content: number;
      readonly notesHeight: number;
      readonly owed: FlowToken['notes'];
      readonly at: FlowToken['at'];
    }
    let best: Break | undefined;
    let y = 0;
    let placed = 0;
    let spaceAfter = 0;
    let keptAbove = false;
    let last: string | null = null;
    let end: FlowToken | undefined;
    /** Restarts on this page, with the length of the content that holds them. */
    const turns: [number, number][] = [];
    const token = (place: FlowToken['at'], notes: FlowToken['notes']): FlowToken => ({
      at: place,
      spaceAfter: 0,
      opensSection: false,
      notes,
      floats: [],
    });
    for (const block of this.blocks.iterate(Math.min(at, this.blocks.size))) {
      last = block.id;
      if (block.breakBefore && line === 0 && placed > 0) {
        end = token({ block: block.id, offset: 0 }, owed);
        break;
      }
      if (line === 0 && placed > 0) y += Math.max(spaceAfter, block.before);
      for (; line < block.lines.length; line += 1) {
        const tall = block.lines[line]!;
        if (placed > 0) {
          const inside = line > 0;
          const rank = (inside ? block.keepLines : keptAbove)
            ? 1
            : inside && (line === 1 || line === block.lines.length - 1)
              ? 2
              : 3;
          // The best break so far is kept, a later one of the same rank wins. One pass.
          if (!best || rank >= best.rank)
            best = {
              rank,
              content: content.length,
              notesHeight,
              owed: [...owed],
              at: { block: block.id, offset: line },
            };
        }
        const refers = block.notes.filter(([where]) => where === line);
        const opensNote = refers.length && !owed.length ? LINE + (notesHeight ? 0 : SEPARATOR) : 0;
        if (placed > 0 && y + tall + notesHeight + opensNote > height) {
          content.length = best!.content;
          end = token(best!.at, best!.owed);
          break;
        }
        content.push(`${block.id}/${line}@${y}`);
        if (line === 0 && block.continuesAt !== undefined)
          turns.push([content.length, block.continuesAt]);
        placed += 1;
        y += tall;
        for (const [where, total] of refers)
          placeNote(`${block.id}-${where}:${total}`, total, 0, y);
      }
      if (end) break;
      keptAbove = block.keepNext;
      spaceAfter = block.after;
      line = 0;
      at += 1;
    }
    end ??= token(null, owed);
    const continuesAt = turns.filter(([length]) => length <= content.length).at(-1)?.[1];
    return {
      start,
      end,
      environment: `h${height}`,
      reads: { from: before, to: end.at === null ? null : last },
      height: 700,
      ...(restart !== undefined ? { restart } : {}),
      ...(continuesAt !== undefined ? { continuesAt } : {}),
      ...(by ? read : {}),
      ...(this.evenHeight === 648 ? {} : { parity }),
      content,
    };
  }
}
