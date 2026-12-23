// `w:linkStyles` (ECMA-376 Part 1, 17.15.1.55) asks for a style update from the template on open.
// The template is on the author's machine. Word did that update there and stored the result, so
// the styles in the file are the ones its author saw, and the ones it keeps when it is saved.

import { expect, test } from 'bun:test';
import { readOoxmlPart, WML_NAMESPACE_URI as W } from '../../store/package/ooxml-tree.ts';
import { buildStyleCascadeTable } from '../style-cascade.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';

function part(name: string, content: string) {
  const xml = `<w:${name} xmlns:w="${W}">${content}</w:${name}>`;
  const read = readOoxmlPart(xml, {
    name: '/word/' + name + '.xml',
    contentType: 'application/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const normal =
  '<w:style w:default="1" w:type="paragraph" w:styleId="Standard"><w:name w:val="Normal"/>' +
  '<w:pPr><w:spacing w:after="0" w:line="240"/></w:pPr>' +
  '<w:rPr><w:sz w:val="20"/></w:rPr></w:style>';
const derived =
  '<w:style w:type="paragraph" w:styleId="Derived"><w:name w:val="Derived"/>' +
  '<w:basedOn w:val="Standard"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>';

function settingsCascade(settings: string) {
  const styles = part(
    'styles',
    '<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>' + normal + derived
  );
  return buildStyleCascadeTable(styles.root, undefined, part('settings', settings).root);
}

test('a file that links its styles to a template shows the styles it holds', () => {
  const document = part(
    'document',
    '<w:body>' +
      '<w:p><w:r><w:t>Default</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr><w:r><w:t>Derived</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:sz w:val="30"/></w:rPr><w:t>Direct</w:t></w:r></w:p>' +
      '</w:body>'
  );
  const layout = layoutSemanticDocument(document, 0, {
    styleCascade: settingsCascade('<w:linkStyles/>'),
    measurer: createFixedMeasurer(6, 12),
  });
  const shown = layout.pages[0]!.fragments.map((p) => {
    if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
    return [p.lines[0]!.spans[0]!.style.fontSizePt, p.spacing.after];
  });
  expect(shown).toEqual([
    [10, 0],
    [9, 0],
    [15, 2],
  ]);
});

test('the link changes nothing, with a template or without one', () => {
  const own = settingsCascade('').cacheToken;
  for (const settings of [
    '<w:linkStyles/>',
    '<w:linkStyles w:val="0"/>',
    '<w:linkStyles/><w:attachedTemplate xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="local"/>',
  ])
    expect(settingsCascade(settings).cacheToken).toBe(own);
});
