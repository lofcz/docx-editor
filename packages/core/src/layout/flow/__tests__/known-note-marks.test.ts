// The marks of the notes stay one object while no edit changes a number: caches of every paragraph
// are asked by it, and each new object is read whole.

import { expect, test } from 'bun:test';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp, type TreeDocOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { document } from './document-stories.ts';

const holds = (node: OoxmlElement, name: string): boolean =>
  node.children.some(
    (child) => child.kind !== 'textValue' && (child.localName === name || holds(child, name))
  );

test('an Enter, a letter and a join without a reference leave the marks as they are', () => {
  let [cases, removed] = [0, 0];
  for (let seed = 1; seed <= 10; seed += 1) {
    const { part: first, options } = document(seed, { notes: true, sections: seed % 2 === 0 }, 2);
    const session = createLayoutSession();
    let part = first;
    let revision = 0;
    const marksAfter = (op?: TreeDocOp) => {
      if (op) {
        const result = applyTreeOp(part, op);
        if (!result.ok) throw new Error(result.reason);
        ({ part } = result);
      }
      layoutSemanticDocument(part, (revision += 1), { ...options, session });
      return session.story!.notes?.marks;
    };
    const paragraphs = (own: OoxmlPart) => {
      const blocks: readonly OoxmlNode[] = (own.root.children[0] as OoxmlElement).children;
      return blocks.filter((child): child is OoxmlElement => child.kind === 'paragraph');
    };
    const marks = marksAfter();
    if (!marks) continue;
    cases += 1;
    const plain = paragraphs(part).find(
      (node) => !holds(node, 'footnoteReference') && !holds(node, 'endnoteReference')
    )!;
    const { id: paragraphId } = plain;
    expect(marksAfter({ op: 'insertText', paragraphId, offset: 1, text: 'x' })).toBe(marks);
    expect(marksAfter({ op: 'splitParagraph', paragraphId, offset: 1 })).toBe(marks);
    const at = paragraphs(part).findIndex(({ id }) => id === paragraphId);
    const secondId = paragraphs(part)[at + 1]!.id;
    expect(marksAfter({ op: 'joinParagraphs', firstId: paragraphId, secondId })).toBe(marks);

    // Without the first reference the notes after it have other numbers.
    const cited = paragraphs(part).find(
      (node) => holds(node, 'footnoteReference') && !holds(node, 'sectPr')
    );
    if (!cited || marks.marks.size < 2) continue;
    removed += 1;
    const next = marksAfter({ op: 'deleteBlock', blockId: cited.id } as TreeDocOp);
    expect(next?.marks.size ?? 0).toBeLessThan(marks.marks.size);
  }
  expect(cases).toBeGreaterThan(6);
  expect(removed).toBeGreaterThan(3);
});
