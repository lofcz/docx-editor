import { applyTreeOp, bodyStoryRoot, paragraphTextOf, storyParagraphs } from '../index.ts';
import { inlineTextMerged, sameInlineTextMetadata } from '../store/tree-op-inline-slices.ts';
import { coalesced } from '../store/tree-op-tracked.ts';
import { readOoxmlPart, type OoxmlNode } from '../package/ooxml-tree.ts';
import { expect, test } from 'bun:test';
import {
  observeCanonicalPrimitiveJournal,
  runObservedStoreTransaction,
} from '../package/canonical-primitive-capture.ts';
import type { CanonicalPrimitiveJournal } from '../package/canonical-primitive-journal.ts';

test('coalescing an empty imported text element keeps the text beside it', () => {
  const part = readOoxmlPart(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t/><w:t>Word</w:t></w:r></w:p></w:body></w:document>',
    {
      name: '/word/document.xml',
      contentType:
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    }
  );
  if (!part.ok) throw Error('Invalid fixture');
  const leaves: OoxmlNode[] = [];
  const walk = (node: OoxmlNode) => {
    if (node.kind === 'text') leaves.push(node);
    if (node.kind !== 'textValue') node.children.forEach(walk);
  };
  walk(part.part.root);
  const store = {};
  const stop = observeCanonicalPrimitiveJournal(store, () => {});
  let next = 0;
  runObservedStoreTransaction(
    store,
    () => {
      for (const [left, right] of [
        [leaves[0]!, leaves[1]!],
        [leaves[1]!, leaves[0]!],
      ]) {
        const merged = inlineTextMerged(() => `new-${next++}`, left!, right!);
        if (merged.kind === 'textValue' || merged.children[0]?.kind !== 'textValue')
          throw Error('Missing text');
        expect(merged.children[0].value).toBe('Word');
      }
    },
    () => true
  );
  stop();
});

test('coalescing normalizes whitespace metadata', () => {
  const parsed = readOoxmlPart(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">the </w:t><w:t>rest</w:t></w:r></w:p></w:body></w:document>',
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!parsed.ok) throw Error('Invalid fixture');
  const texts: OoxmlNode[] = [];
  const visit = (node: OoxmlNode) => {
    if (node.kind === 'text') texts.push(node);
    if (node.kind !== 'textValue') node.children.forEach(visit);
  };
  visit(parsed.part.root);
  const [left, right] = texts;
  if (left?.kind !== 'text' || right?.kind !== 'text') throw Error('Missing text');
  expect(sameInlineTextMetadata(left, right)).toBe(false);
  const store = {};
  const stop = observeCanonicalPrimitiveJournal(store, () => {});
  runObservedStoreTransaction(
    store,
    () => {
      let next = 0;
      const joined = coalesced(() => `joined-${next++}`, texts);
      expect(joined).toHaveLength(1);
      const leaf = joined[0]?.kind !== 'textValue' ? joined[0]?.children[0] : undefined;
      if (leaf?.kind !== 'textValue') throw Error('Missing joined text');
      expect(leaf.value).toBe('the rest');
      const owned = {
        ...right,
        attributes: [{ namespaceUri: 'urn:owner', prefix: 'o', localName: 'id', value: 'other' }],
      };
      expect(coalesced(() => `joined-${next++}`, [left, owned])).toHaveLength(2);
    },
    () => true
  );
  stop();
});

test('coalescing native text preserves boundary spaces when imported xml:space is default', () => {
  const part = readOoxmlPart(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve"> left </w:t><w:t xml:space="default"> right </w:t></w:r></w:p></w:body></w:document>',
    {
      name: '/word/document.xml',
      contentType:
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    }
  );
  if (!part.ok) throw Error('Invalid fixture');
  const texts: OoxmlNode[] = [];
  const visit = (node: OoxmlNode) => {
    if (node.kind === 'text') texts.push(node);
    if (node.kind !== 'textValue') node.children.forEach(visit);
  };
  visit(part.part.root);
  let next = 0;
  const merged = inlineTextMerged(() => `joined-${next++}`, texts[0]!, texts[1]!);
  if (merged.kind === 'textValue' || merged.children[0]?.kind !== 'textValue')
    throw Error('Missing text');
  // The reader drops the boundary spaces that Word does not show without xml:space="preserve".
  expect(merged.children[0].value).toBe(' left right');
  expect(
    merged.attributes.some((attr) => attr.localName === 'space' && attr.value === 'default')
  ).toBe(false);
});

for (const [value, offset, insert] of [
  ['A ', 1, ' peer'],
  ['aaaa', 1, 'a'],
  ['😀 😀', 3, '😀 '],
] as const)
  test(`native typing keeps its exact primitive boundary: ${JSON.stringify([value, offset, insert])}`, () => {
    const loaded = readOoxmlPart(
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">${value}</w:t></w:r></w:p></w:body></w:document>`,
      { name: '/word/document.xml', contentType: 'application/xml' }
    );
    if (!loaded.ok) throw Error(loaded.reason);
    const store = {},
      journals: CanonicalPrimitiveJournal[] = [];
    const stop = observeCanonicalPrimitiveJournal(store, (journal) => journals.push(journal));
    const paragraphId = storyParagraphs(bodyStoryRoot(loaded.part)!)[0]!.id;
    let output = loaded.part;
    runObservedStoreTransaction(
      store,
      () => {
        const result = applyTreeOp(loaded.part, {
          op: 'insertText',
          paragraphId,
          offset,
          text: insert,
        });
        if (!result.ok) throw Error(result.reason);
        output = result.part;
      },
      () => true
    );
    stop();
    expect(paragraphTextOf(output, paragraphId)).toBe(
      value.slice(0, offset) + insert + value.slice(offset)
    );
    const splices = journals[0]!.effects.filter((e) => e.kind === 'spliceText');
    expect(splices).toHaveLength(1);
    expect(splices[0]).toMatchObject({ utf16Start: offset, deleteCount: 0, insert });
    expect(Object.keys(splices[0]!).sort()).toEqual([
      'deleteCount',
      'insert',
      'kind',
      'logicalId',
      'utf16Start',
    ]);
  });
