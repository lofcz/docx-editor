// The names that children give are carried over an edit. After any edits, undo included, they are
// those that a reader finds who never saw an earlier version.

import { expect, test } from 'bun:test';
import { ChildNames, recordChildSplices } from '../package/child-edits.ts';
import type { OoxmlNode } from '../package/ooxml-tree.ts';

type Child = OoxmlNode & { readonly names: readonly string[] };

const namesOf = (child: OoxmlNode): readonly string[] => (child as Child).names;

function randomFrom(seed: number): (below: number) => number {
  let state = seed;
  return (below) => (state = (state * 48271) % 2147483647) % below;
}

for (const backwards of [false, true])
  test(`carried names are those of a fresh read${backwards ? ', read backwards' : ''}`, () => {
    for (let seed = 1; seed <= 40; seed += 1) {
      const random = randomFrom(seed);
      const child = (): Child => {
        // Most children give the same names, and a rare name comes and goes.
        const names = ['a', 'b', 'c', 'd', 'e', 'f'].filter((_, at) => random(2 + at * 12) === 0);
        return { kind: 'textValue', names } as unknown as Child;
      };
      const carried = new ChildNames(namesOf, backwards);
      let children: readonly Child[] = Array.from({ length: 80 + random(40) }, child);
      const history = [children];
      carried.of(children);
      for (let step = 0; step < 60; step += 1) {
        if (random(6) === 0) children = history[random(history.length)]!;
        else {
          // One transaction can hold several edits, and only its last list is read.
          for (let edit = random(3); edit >= 0; edit -= 1) {
            const from = random(children.length);
            const to = Math.min(children.length, from + random(3));
            const come = Array.from({ length: random(3) }, child);
            const next = [...children.slice(0, from), ...come, ...children.slice(to)];
            recordChildSplices(children, next, [
              { from, to, nextFrom: from, nextTo: from + come.length },
            ]);
            children = next;
          }
          history.push(children);
        }
        expect({ seed, step, names: carried.of(children) }).toEqual({
          seed,
          step,
          names: new ChildNames(namesOf, backwards).of([...children]),
        });
      }
    }
  });

test('an edit reads the children that it changed', () => {
  let read = 0;
  const names = new ChildNames((child) => {
    read += 1;
    return namesOf(child);
  });
  const child = (own: readonly string[]) => ({ kind: 'textValue', names: own }) as unknown as Child;
  const before = Array.from({ length: 5000 }, () => child(['a']));
  const first = names.of(before);
  read = 0;
  const after = [...before.slice(0, 2500), child(['a']), child(['a']), ...before.slice(2501)];
  recordChildSplices(before, after, [{ from: 2500, to: 2501, nextFrom: 2500, nextTo: 2502 }]);
  expect(names.of(after)).toBe(first);
  expect(read).toBeLessThan(8);
});
