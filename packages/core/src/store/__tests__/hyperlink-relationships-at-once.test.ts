import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { ensureHyperlinkRelationship, ensureHyperlinkRelationships } from '../package/hyperlink-part.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../package/ooxml-package.ts';

const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function open(): OoxmlPackage {
  const read = readOoxmlPackage(
    zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId7" Type="${R}/hyperlink" Target="https://known.example/" TargetMode="External"/></Relationships>`
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}"><w:body><w:p/></w:body></w:document>`
      ),
    })
  );
  if (!read.ok) throw new Error(read.reason);
  return read.package;
}

test('many links written at once give what they give one after another', () => {
  const urls = [
    'https://a.example/1',
    'https://known.example/',
    'javascript:alert(1)',
    'https://a.example/2',
    'https://a.example/1',
  ];
  let one = open();
  const ids = urls.map((url) => {
    const ensured = ensureHyperlinkRelationship(one, url);
    if (ensured) one = ensured.pkg;
    return ensured?.relationshipId ?? null;
  });
  const all = ensureHyperlinkRelationships(open(), urls)!;
  expect(all.relationshipIds).toEqual(ids);
  expect(ids).toEqual(['rId8', 'rId7', null, 'rId9', 'rId8']);
  expect(all.pkg.externalTargets).toEqual(one.externalTargets);
  expect(all.pkg.relationships).toEqual(one.relationships);
  const rels = (pkg: OoxmlPackage) => {
    const { root } = pkg.parts.get('/word/_rels/document.xml.rels')!;
    return root.children.map((node) => 'attributes' in node && node.attributes.map(({ value }) => value));
  };
  expect(rels(all.pkg)).toEqual(rels(one));
});
