// A file can arrive with a package fault: a relationship whose part is missing. The fault is
// the file's own, so it must not refuse edits that did not cause it. A new fault still does.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  TreeDocumentStore,
  bodyStoryRoot,
  paragraphTextOf,
  readOoxmlPackage,
  relationshipsOf,
  storyParagraphs,
  validatePackageInvariants,
  withRelationship,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../index.ts';

const FIXTURE = resolve(
  import.meta.dir,
  '../../../../../e2e/fixtures/comprehensive-element-test.docx'
);
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

function read(bytes: Uint8Array): OoxmlPackage {
  const loaded = readOoxmlPackage(bytes);
  if (!loaded.ok) throw new Error(loaded.reason);
  return loaded.package;
}

/** The fixture as a file whose relationship of `kind` points at a part that is not there. */
function damaged(kind: 'image' | 'header', target: string): OoxmlPackage {
  const pkg = read(new Uint8Array(readFileSync(FIXTURE)));
  const linked = withRelationship(pkg, pkg.mainDocumentPart, RELS + kind, target);
  return read(writeOoxmlPackage(linked.pkg));
}

function firstParagraphId(pkg: OoxmlPackage): string {
  return storyParagraphs(bodyStoryRoot(pkg.parts.get(pkg.mainDocumentPart)!)!)[0]!.id;
}

describe('a package fault the file came with', () => {
  for (const [kind, target] of [
    ['image', 'media/lost.png'],
    ['image', 'NULL'],
    ['header', 'lost-header.xml'],
  ] as const) {
    test(`a missing ${kind} part (${target}) keeps the document editable`, () => {
      const pkg = damaged(kind, target);
      expect(validatePackageInvariants(pkg).ok).toBe(false);
      const store = new TreeDocumentStore(pkg, pkg.mainDocumentPart);
      const paragraphId = firstParagraphId(pkg);
      for (const text of ['A', 'B']) {
        const result = store.transact((ctx) => {
          ctx.apply({ op: 'insertText', paragraphId, offset: 0, text });
        });
        expect(result.ok).toBe(true);
      }
      expect(paragraphTextOf(store.part, paragraphId)?.startsWith('BA')).toBe(true);

      // The writer keeps the relationship as the file had it.
      const again = read(writeOoxmlPackage(store.package));
      expect(relationshipsOf(again, again.mainDocumentPart).map((r) => r.rawTarget)).toEqual(
        relationshipsOf(pkg, pkg.mainDocumentPart).map((r) => r.rawTarget)
      );
    });
  }

  test('a new dangling relationship is still refused, also to the same missing part', () => {
    const pkg = damaged('image', 'media/lost.png');
    const store = new TreeDocumentStore(pkg, pkg.mainDocumentPart);
    for (const target of ['media/lost.png', 'media/other.png']) {
      const result = store.transact((ctx) => {
        ctx.applyPackage(
          (current) =>
            withRelationship(current, current.mainDocumentPart, RELS + 'header', target).pkg
        );
      });
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.reason).toBe('package-invariant');
    }
    expect(store.package).toBe(pkg);
  });
});
