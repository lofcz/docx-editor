import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import { PageFlow } from '../page-flow.ts';
import { checkSettled, settle } from './flow-checks.ts';
import { randomFrom, toyBlock, ToySource, type ToyBlock } from './toy-story.ts';

// 24 stories with 12 rounds of edits each, every round checked against a fresh layout.
setDefaultTimeout(120_000);

describe('page flow', () => {
  test('random edits, jumps and interrupted steps give the pages of a fresh layout', () => {
    for (let seed = 1; seed <= 24; seed += 1) {
      const random = randomFrom(seed);
      const hard = seed % 2 === 0;
      let blocks = Array.from({ length: 20 + random(120) }, () => toyBlock(random, hard));
      let source = ToySource.from(blocks, seed % 3 === 0 ? 560 : 648);
      const flow = new PageFlow(source);
      for (let round = 0; round < 12; round += 1) {
        for (let edits = 1 + random(3); edits > 0; edits -= 1) {
          const from = random(blocks.length);
          let to = from;
          let added: ToyBlock[] = [];
          const kind = random(4);
          if (kind === 0)
            added = Array.from({ length: 1 + random(4) }, () => toyBlock(random, hard));
          else if (kind === 1 && blocks.length > 12)
            to = Math.min(blocks.length, from + 1 + random(6));
          else {
            const old = blocks[from]!;
            to = from + 1;
            const count = Math.max(1, old.lines.length + random(5) - 2);
            added = [
              {
                ...old,
                lines: Array.from({ length: count }, (_, line) => old.lines[line] ?? 14),
                notes: old.notes.filter(([line]) => line < count),
              },
            ];
          }
          source = source.replace(from, to, added);
          blocks = [...blocks.slice(0, from), ...added, ...blocks.slice(to)];
          flow.follow(source, [{ from, to }]);
          if (random(3) === 0) flow.open(source.tokenAt(random(blocks.length)));
          for (let steps = random(4); steps > 0; steps -= 1)
            flow.step(random(2) ? random(flow.entries.size) : 0);
        }
        settle(flow);
        checkSettled(flow, source);
      }
    }
  });

  test('an edit fills the same pages in a short and in a long story', () => {
    const costOf = (length: number): number[] => {
      const random = randomFrom(11);
      const blocks = Array.from({ length }, (_, at) => ({
        ...toyBlock(random, false),
        breakBefore: at % 90 === 0,
        restart: undefined,
      })) as ToyBlock[];
      let source = ToySource.from(blocks);
      const flow = new PageFlow(source);
      settle(flow);
      const before = ToySource.fills;
      for (let edit = 0; edit < 60; edit += 1) {
        const at = random(length);
        const old = source.blocks.get(at)!;
        source = source.replace(at, at + 1, [{ ...old, lines: [...old.lines, 14] }]);
        flow.follow(source, [{ from: at, to: at + 1 }]);
        settle(flow);
      }
      return [flow.entries.size, (ToySource.fills - before) / 60];
    };
    const [shortPages, short] = costOf(260);
    const [longPages, long] = costOf(7800);
    expect(longPages!).toBeGreaterThan(shortPages! * 20);
    expect(long!).toBeLessThan(short! * 2);
  });
});
