// A fragment without a styles part names built-in styles: the document it lands in gives them
// their look, by id or by the standard name, and a document without them gets the built-in one.

import { expect, test } from 'bun:test';
import { mergeFragmentIntoPackage } from '../store/clipboard-fragment-merge.ts';
import { stylesPartOf } from '../package/ooxml-indexes.ts';
import { serializeOoxmlPart, type OoxmlNode } from '../package/ooxml-tree.ts';
import { buildPackage, W } from './clipboard-fragment-fixtures.ts';

const styles = (inner: string) => ({
  'word/styles.xml': `<w:styles xmlns:w="${W}">${inner}</w:styles>`,
});
const paragraphStyle = (id: string, name: string, more = '') =>
  `<w:style w:type="paragraph" ${more}w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
const projected = () =>
  buildPackage(
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Head</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>link</w:t></w:r></w:p>'
  );

function idsNamed(nodes: readonly OoxmlNode[], localName: string): string[] {
  return nodes.flatMap((node) => {
    if (node.kind === 'textValue') return [];
    const own = node.localName === localName ? [node.attributes[0]!.value] : [];
    return [...own, ...idsNamed(node.children, localName)];
  });
}

function merge(target: ReturnType<typeof buildPackage>) {
  const merged = mergeFragmentIntoPackage(target, projected(), target.mainDocumentPart);
  if (!merged.ok) throw new Error(merged.reason);
  const part = stylesPartOf(merged.pkg);
  return {
    heading: idsNamed(merged.blocks, 'pStyle'),
    link: idsNamed(merged.blocks, 'rStyle'),
    xml: part ? serializeOoxmlPart(part) : '',
  };
}

test('a localized document gives the heading its own style', () => {
  const target = buildPackage(
    '<w:p/>',
    styles(
      paragraphStyle('Normln', 'Normal', 'w:default="1" ') +
        paragraphStyle('Nadpis1', 'heading 1') +
        '<w:style w:type="character" w:styleId="Hypertextovodkaz"><w:name w:val="Hyperlink"/></w:style>'
    )
  );
  const { heading, link, xml } = merge(target);
  expect(heading).toEqual(['Nadpis1']);
  expect(link).toEqual(['Hypertextovodkaz']);
  // Nothing was added to the document's styles.
  expect(xml.split('<w:style ').length - 1).toBe(3);
});

test('a document without the style gets the built-in one, on its own base style', () => {
  const { heading, link, xml } = merge(
    buildPackage('<w:p/>', styles(paragraphStyle('Normln', 'Normal', 'w:default="1" ')))
  );
  expect(heading).toEqual(['Heading1']);
  expect(link).toEqual(['Hyperlink']);
  expect(xml).toMatch(
    /<w:style [^>]*w:styleId="Heading1"[^>]*><w:name w:val="heading 1"\/><w:basedOn w:val="Normln"\/>/
  );
  expect(xml).toContain('<w:outlineLvl w:val="0"/>');
});

test('a document without a styles part gets one', () => {
  const { heading, xml } = merge(buildPackage('<w:p/>'));
  expect(heading).toEqual(['Heading1']);
  expect(xml).toContain('w:styleId="Heading1"');
  expect(xml).toContain('w:styleId="Hyperlink"');
});
