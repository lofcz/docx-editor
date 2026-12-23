// An edit gives a new list of blocks to the section that it stands in, and to no other one.

import { expect, test } from 'bun:test';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../semantic-layout.ts';
import { document } from './document-stories.ts';

test('the sections beside an edit keep the lists of their blocks', () => {
  let held = 0;
  for (let seed = 1; seed <= 12; seed += 1) {
    const { part, options } = document(seed, { sections: true }, 3);
    const session = createLayoutSession();
    layoutSemanticDocument(part, 1, { ...options, session });
    for (const [number, { list }] of session.story!.bodies!.of.entries()) {
      const before = session.story!.bodies!;
      const first = list.find(({ kind }) => kind === 'paragraph');
      if (!first) continue;
      const split = applyTreeOp(part, { op: 'splitParagraph', paragraphId: first.id, offset: 0 });
      if (!split.ok) continue;
      layoutSemanticDocument(split.part, 1, { ...options, session });
      const { blocks, of } = session.story!.bodies!;
      expect(of.length).toBe(before.of.length);
      for (const [at, { from, to, list: now }] of of.entries()) {
        expect(now).toEqual(blocks.slice(from, to));
        expect(now === before.of[at]!.list).toBe(at !== number);
        if (at !== number) held += 1;
      }
      layoutSemanticDocument(part, 1, { ...options, session });
      for (const [at, section] of session.story!.bodies!.of.entries()) {
        expect(section.list).toEqual(before.of[at]!.list);
        if (at !== number) expect(section.list).toBe(before.of[at]!.list);
      }
    }
  }
  expect(held).toBeGreaterThan(0);
});
