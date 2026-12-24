// Documents with the same styles text hold one tree of it, and an edit of one leaves the other.

import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { readOoxmlPackage } from '../package/ooxml-package.ts';
import { replaceNode } from '../package/ooxml-edit.ts';
import { serializeOoxmlPart, type OoxmlElement } from '../package/ooxml-tree.ts';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

function read(text: string, style = 'Title', limits?: { maxElements: number }) {
  const bytes = zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
        `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/styles" Target="styles.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document ${W}><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`
    ),
    'word/styles.xml': strToU8(
      `<w:styles ${W}><w:style w:type="paragraph" w:styleId="${style}"><w:name w:val="${style}"/></w:style></w:styles>`
    ),
  });
  return readOoxmlPackage(bytes, limits && { xml: { maxBytes: 1_000_000, ...limits } });
}
function parts(...args: Parameters<typeof read>) {
  const result = read(...args);
  if (!result.ok) throw new Error(result.reason);
  const { parts: all } = result.package;
  return { styles: all.get('/word/styles.xml')!, document: all.get('/word/document.xml')! };
}

test('two documents share the tree of the same styles, never that of their text', () => {
  const [one, two] = [parts('same'), parts('same')];
  expect(two.styles).toBe(one.styles);
  expect(two.document).not.toBe(one.document);
  expect(parts('same', 'Other').styles).not.toBe(one.styles);
});

test('an edit of the styles in one document leaves the other as it was', () => {
  const [one, two] = [parts('one'), parts('two')];
  const before = serializeOoxmlPart(two.styles);
  const style = one.styles.root.children[0] as OoxmlElement;
  const edited = replaceNode(one.styles, style.id, { ...style, children: [] } as OoxmlElement);
  expect(edited.ok && serializeOoxmlPart(edited.part)).not.toBe(before);
  expect(serializeOoxmlPart(two.styles)).toBe(before);
  expect(serializeOoxmlPart(parts('three').styles)).toBe(before);
});

test('a smaller limit still refuses a text that was read under a larger one', () => {
  const one = parts('one');
  expect(one.styles).toBeDefined();
  expect(read('one', 'Title', { maxElements: 2 }).ok).toBe(false);
});
