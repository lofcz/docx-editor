import { expect, test } from 'bun:test';
import { TokenNames } from '../token-names.ts';

test('a text keeps its name while it is asked for, and no name is given twice', () => {
  const names = new TokenNames();
  const kept = names.of('asked for again and again');
  const given = new Set([kept]);
  for (let at = 0; at < 40_000; at += 1) {
    const name = names.of(`text ${at}`);
    expect(given.has(name)).toBe(false);
    given.add(name);
    if (at % 1_000 === 0) expect(names.of('asked for again and again')).toBe(kept);
  }
  // Nobody asked for this one in a long time. It is let go, and its old name stays its own.
  expect(given.has(names.of('text 0'))).toBe(false);
  expect(names.of('')).toBe('');
});
