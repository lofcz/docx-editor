/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/pro/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { expect, test } from 'bun:test';
import { bodyStoryRoot, storyParagraphs, type OoxmlElement } from '@docx-editor.dev/core/store';
import { DOCUMENT_STRUCTURAL_TEXT_ATTRIBUTE_KEYS } from '../index.ts';
import { DEFAULT_DOCUMENT_LIMITS } from '../document/limits.ts';
import { linearizeParagraph } from '../document/paragraph-linear.ts';
import { encodeAttributes } from '../document/paragraph-text.ts';
import { createPeerHarness, zipDocument } from './document-peer-support.ts';

test('a session names the shared text attributes that carry native structure', async () => {
  const harness = createPeerHarness('structural-text-attribute-keys');
  try {
    const { alice } = await harness.pair(
      zipDocument('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Text</w:t></w:r></w:p>')
    );
    const keys = alice.room.session.structuralTextAttributeKeys;
    expect(keys).toBe(DOCUMENT_STRUCTURAL_TEXT_ATTRIBUTE_KEYS);
    expect(Object.isFrozen(keys)).toBe(true);

    // What the list leaves out of formatted text is its visible formatting only.
    const pkg = harness.packageOf(alice);
    const paragraph = storyParagraphs(
      bodyStoryRoot(pkg.parts.get(pkg.mainDocumentPart)!)!
    )[0] as OoxmlElement;
    const [item] = linearizeParagraph(paragraph).items;
    const shared = Object.keys(
      encodeAttributes(item!.attributes, paragraph.id, DEFAULT_DOCUMENT_LIMITS)
    );
    expect(shared).toEqual(expect.arrayContaining([...keys!]));
    expect(shared.filter((key) => !keys!.includes(key))).toEqual(['p:b']);
  } finally {
    harness.cleanup();
  }
});
