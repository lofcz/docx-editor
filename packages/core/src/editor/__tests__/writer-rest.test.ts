import { expect, test } from 'bun:test';
import { ORIGIN_IDS } from '../../store/registry/frozen-ids.ts';
import type { TreeModelChange } from '../../store/store/tree-store.ts';
import type { Editor } from '../../contracts/editor.ts';
import {
  createWriterRest,
  noteCommit,
  shareWriterRest,
  whenWriterRests,
  WRITER_REST_MS,
} from '../writer-rest.ts';

/** Timers over a clock that only `pass` moves. */
function clock() {
  let time = 0;
  let next = 0;
  const pending = new Map<number, { readonly at: number; readonly run: () => void }>();
  const pass = (ms: number): void => {
    const end = time + ms;
    for (;;) {
      const [first] = [...pending].filter(([, { at }]) => at <= end).sort(([, a], [, b]) => a.at - b.at);
      if (!first) break;
      pending.delete(first[0]);
      time = Math.max(time, first[1].at);
      first[1].run();
    }
    time = Math.max(time, end);
  };
  const rest = createWriterRest(
    {
      setTimeout: (run, delay = 0) => (pending.set((next += 1), { at: time + delay, run }), next),
      clearTimeout: (handle) => void pending.delete(handle ?? -1),
    },
    () => time
  );
  return { rest, pass, spend: (ms: number) => void (time += ms), timers: () => pending.size };
}

test('work waits until the writer stops, and runs once', () => {
  const { rest, pass, timers } = clock();
  const done: string[] = [];
  rest.active();
  rest.whenAtRest(() => done.push('pages'));
  rest.whenAtRest(() => done.push('search'));
  for (let key = 0; key < 20; key += 1) {
    pass(WRITER_REST_MS - 1);
    rest.active();
  }
  expect(done).toEqual([]);
  pass(WRITER_REST_MS - 1);
  expect(done).toEqual([]);
  pass(1);
  expect(done).toEqual(['pages', 'search']);
  pass(10_000);
  expect(done).toHaveLength(2);
  expect(timers()).toBe(0);
});

test('work that somebody sees runs while the writing goes on', () => {
  const { rest, pass } = clock();
  const done: string[] = [];
  rest.active();
  rest.whenAtRest(() => done.push('pages'));
  rest.whenAtRest(() => done.push('faces'), 1000);
  for (let key = 0; key < 9; key += 1) {
    pass(100);
    rest.active();
  }
  expect(done).toEqual([]);
  pass(100);
  expect(done).toEqual(['faces']);
});

test('a cancelled wait does nothing, and one that throws stops no other', () => {
  const { rest, pass } = clock();
  const done: string[] = [];
  rest.whenAtRest(() => done.push('no'))();
  rest.whenAtRest(() => {
    throw new Error('broken');
  });
  rest.whenAtRest(() => done.push('yes'));
  expect(() => pass(0)).toThrow('broken');
  pass(0);
  expect(done).toEqual(['yes']);
});

test('steps give way to a key and go on after it', () => {
  const { rest, pass, spend } = clock();
  let steps = 0;
  rest.active();
  rest.workAtRest(() => {
    steps += 1;
    // The writer comes back during the third step.
    if (steps === 3) rest.active();
    spend(20);
    return steps === 5;
  });
  pass(WRITER_REST_MS + 40);
  expect(steps).toBe(3);
  pass(WRITER_REST_MS - 21);
  expect(steps).toBe(3);
  pass(60);
  expect(steps).toBe(5);
});

test("a peer's commit holds back the pages, never what waits for this writer alone", () => {
  const { rest, pass } = clock();
  const done: string[] = [];
  const commit = (origin: string, actorId?: string) =>
    noteCommit(rest, { origin, actorId } as unknown as TreeModelChange, 'alice');
  const wait = () => {
    rest.whenAtRest(() => done.push('pages'));
    rest.whenAtRest(() => done.push('faces'), 3000, true);
  };
  commit(ORIGIN_IDS.mutationRemote, 'bob');
  wait();
  pass(0);
  expect(done).toEqual(['faces']);
  pass(WRITER_REST_MS);
  expect(done).toEqual(['faces', 'pages']);

  // An own edit, and an own undo that comes back over the collaboration, are this writer's.
  for (const own of [
    () => commit('local'),
    () => commit(ORIGIN_IDS.mutationRemote, 'alice'),
  ]) {
    done.length = 0;
    own();
    wait();
    pass(WRITER_REST_MS - 1);
    expect(done).toEqual([]);
    pass(1);
    expect(done.toSorted()).toEqual(['faces', 'pages']);
  }
});

test('work of the host waits for the rest of its editor', () => {
  const { rest, pass } = clock();
  const editor = {} as Editor;
  shareWriterRest(editor, rest);
  const done: string[] = [];
  whenWriterRests(editor, () => done.push('steps'));
  // The change that asked for the work is noted after its listeners ran.
  rest.active();
  whenWriterRests(editor, () => done.push('cancelled'))();
  pass(WRITER_REST_MS - 1);
  expect(done).toEqual([]);
  pass(1);
  expect(done).toEqual(['steps']);
});
