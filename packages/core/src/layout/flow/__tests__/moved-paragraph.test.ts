// A block that only moved keeps its record with new tops. Such a record has to equal one that is
// made anew, to the last digit, also when the block goes to another page and back.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { buildNumberingIndex } from '../../numbering-index.ts';
import { storyBlocks } from '../../story-roots.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(60_000);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
function read(name: string, xml: string): OoxmlPart {
  const result = readOoxmlPart(xml, { name, contentType: 'application/xml' });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const numbering = read(
  '/word/numbering.xml',
  `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>` +
    '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>' +
    '</w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
);
const options = {
  measurer: createFixedMeasurer(6.1, 13.7),
  numberingIndex: buildNumberingIndex(numbering.root),
  geometry: { width: 300, height: 420, margin: { top: 31.3, right: 30, bottom: 31.3, left: 30 } },
};

/** Paragraph properties (CT_PPr, ECMA-376 Part 1, 17.3.1.26) that show at the edges of a block. */
const KINDS = [
  '',
  '<w:spacing w:before="130" w:after="170"/>',
  '<w:jc w:val="center"/>',
  '<w:jc w:val="both"/>',
  '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>',
  '<w:shd w:val="clear" w:fill="FFFF00"/>',
  '<w:pBdr><w:top w:val="single" w:sz="8" w:space="1"/><w:bottom w:val="single" w:sz="8" w:space="1"/></w:pBdr>',
  '<w:bidi/>',
  '<w:keepNext/>',
];

function story(random: (below: number) => number): OoxmlPart {
  const blocks = Array.from({ length: 70 }, () => {
    const kind = KINDS[random(KINDS.length)]!;
    const text = 'some words of text '.repeat(random(9)).trim();
    return `<w:p><w:pPr>${kind}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  });
  const xml = `<w:document xmlns:w="${W}"><w:body>${blocks.join('')}</w:body></w:document>`;
  return read('/word/document.xml', xml);
}

const fragmentsIn = (part: OoxmlPart, revision: number, session = createLayoutSession()) =>
  layoutSemanticDocument(part, revision, { ...options, session }).pages.map(
    ({ fragments }) => fragments
  );

test('a record that moved equals one that is made anew', () => {
  for (let seed = 1; seed <= 20; seed += 1) {
    const random = randomFrom(seed);
    const session = createLayoutSession();
    let part = story(random);
    fragmentsIn(part, 1, session);
    for (let revision = 2; revision <= 12; revision += 1) {
      const blocks = storyBlocks(part);
      const at = random(12);
      const { id } = blocks[at]!;
      const result = applyTreeOp(
        part,
        random(2) === 0
          ? { op: 'splitParagraph', paragraphId: id, offset: 0 }
          : { op: 'insertText', paragraphId: id, offset: 0, text: 'more words here '.repeat(4) }
      );
      if (!result.ok) throw new Error(result.reason);
      part = result.part;
      const kept = fragmentsIn(part, revision, session);
      expect(JSON.stringify(kept)).toBe(JSON.stringify(fragmentsIn(part, revision)));
    }
  }
});
