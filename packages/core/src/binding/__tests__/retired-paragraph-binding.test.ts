import { expect, test } from 'bun:test';
import { allParagraphs } from '../story-paragraphs.ts';
import { bodyParagraphs, treeToDoc, docToTreeOps } from '../tree-binding.ts';
import { part, apply } from '../../store/__tests__/tracked-edit-fixture.ts';
import { bodyStoryRoot, findNode } from '../../store/index.ts';

const p = '<w:p><w:r><w:t>Kept</w:t></w:r></w:p>';
const retired =
  '<w:p><w:pPr><r:retired xmlns:r="urn:docx-editor.dev:review:retired-paragraph:1"/></w:pPr></w:p>';

test('body and all-story projection caches exclude an empty retired sibling without deleting its identity', () => {
  const next = part(p + retired);
  const [kept, old] = bodyStoryRoot(next)!.children.map((node) => node.id);
  expect(findNode(next, old!)).not.toBeNull();
  for (let n = 0; n < 2; n++) {
    expect(bodyParagraphs(next).map((node) => node.id)).toEqual([kept!]);
    expect(allParagraphs(next).map((node) => node.id)).toEqual([kept!]);
    const doc = treeToDoc(next);
    expect(doc.childCount).toBe(1);
    expect(doc.textContent).toBe('Kept');
    expect(docToTreeOps(next, doc)).toMatchObject({ ok: true, ops: [] });
  }
  const peer = apply(next, { op: 'insertText', paragraphId: old!, offset: 0, text: 'Peer' });
  expect(allParagraphs(peer).map((node) => node.id)).toEqual([kept!, old!]);
  expect(treeToDoc(peer).textContent).toBe('KeptPeer');
  expect(allParagraphs(next).map((node) => node.id)).toEqual([kept!]);
});
