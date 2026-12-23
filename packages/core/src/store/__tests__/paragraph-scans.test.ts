// Answers about a whole part go from version to version with an Enter, a Backspace, a key or a
// removal. After each edit they must equal the answers for a copy that nobody edited.

import { expect, test } from 'bun:test';
import { collectSymbolFontFamilies } from '../../binding/document-catalog.ts';
import { storyCarriesCommentAnchor } from '../../binding/story-text-reads.ts';
import { contentControlsIn } from '../package/content-control-nodes.ts';
import { collectSectionPropertyNodes } from '../package/hf-references.ts';
import { collectNoteReferences } from '../package/note-references.ts';
import { ancestorsOf, parentNodeOf } from '../package/ooxml-edit.ts';
import { readOoxmlPart, type OoxmlElement, type OoxmlPart } from '../package/ooxml-tree.ts';
import { mintParaId, mintSplitParaId, usedParaIds } from '../package/para-id.ts';
import { collectRenderedFontFamilies } from '../package/rendered-fonts.ts';
import { detectBodyTocs } from '../package/toc-detect.ts';
import { carriedFieldDepth } from '../store/cross-paragraph-field.ts';
import { mayHaveRevisionSite } from '../store/revision-site-candidates.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { bodyStoryRoot, storyParagraphs } from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

let state = 17;
const random = (below: number): number => {
  state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
  return Math.floor((state / 0x80000000) * below);
};

let named = 1;
const paragraph = (content: string) =>
  `<w:p w14:paraId="${(named++).toString(16).toUpperCase().padStart(8, '0')}">${content}</w:p>`;
const face = (name: string, text: string) =>
  `<w:r><w:rPr><w:rFonts w:ascii="${name}"/></w:rPr><w:t>${text}</w:t></w:r>`;
const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;

function block(): string {
  switch (random(18)) {
    case 0:
      return paragraph(face('Lora', 'one') + '<w:r><w:footnoteReference w:id="2"/></w:r>');
    case 1:
      return paragraph(field('begin') + '<w:r><w:instrText> IF 1 = 1 </w:instrText></w:r>');
    case 2:
      return paragraph(field('end') + face('Inter', 'after'));
    case 3:
      return paragraph('<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>');
    case 4:
      return `<w:sdt><w:sdtContent>${paragraph(face('Inter', 'inside'))}</w:sdtContent></w:sdt>`;
    case 5:
      return `<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>${paragraph(face('Oswald', 'cell'))}</w:tc></w:tr></w:tbl>`;
    case 6: {
      const inner = `<w:sdt><w:sdtContent>${paragraph(face('Inter', 'deep'))}</w:sdtContent></w:sdt>`;
      return `<w:sdt><w:sdtPr><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent>${paragraph(face('Lora', 'a'))}${inner}${paragraph(face('Lora', 'b'))}</w:sdtContent></w:sdt>`;
    }
    case 8:
      return `<w:sdt><w:sdtContent>${paragraph(face('Lora', 'x'))}<w:sdt><w:sdtContent><w:p><w:pPr><w:sectPr/></w:pPr></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>`;
    case 9:
      return '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>end</w:t></w:r></w:p>';
    case 7:
      return `<w:sdt><w:sdtContent>${paragraph(`${field('begin')}<w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>${field('separate')}`)}${paragraph(face('Inter', 'row'))}${paragraph(field('end'))}</w:sdtContent></w:sdt>`;
    default:
      return paragraph(face(random(2) ? 'Inter' : 'Lora', 'text'));
  }
}

test('edits of paragraphs carry the scans of a part exactly', () => {
  const theme = { major: null, minor: null, majorEastAsia: null, minorEastAsia: null };
  for (let document = 0; document < 12; document += 1) {
    const read = readOoxmlPart(
      `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${Array.from({ length: 70 }, block).join('')}</w:body></w:document>`,
      { name: '/word/document.xml', contentType: 'app/xml' }
    );
    if (!read.ok) throw new Error(read.reason);
    let part = read.part;
    const answers = (of: OoxmlPart) => ({
      notes: collectNoteReferences(of),
      depths: storyParagraphs(bodyStoryRoot(of)!).map(({ id }) => carriedFieldDepth(of, id)),
      tocs: detectBodyTocs(of),
      sections: collectSectionPropertyNodes(of.root),
      controls: contentControlsIn(of.root),
      commented: storyCarriesCommentAnchor(of.root),
      revised: mayHaveRevisionSite(of.root),
      symbols: collectSymbolFontFamilies([of.root]),
      fonts: collectRenderedFontFamilies([of.root], null, theme as never),
    });
    answers(part);
    for (let step = 0; step < 40; step += 1) {
      const ids = storyParagraphs(bodyStoryRoot(part)!).map(({ id }) => id);
      const at = random(ids.length - 1);
      const edits = [
        { op: 'splitParagraph', paragraphId: ids[at]!, offset: random(2) },
        { op: 'joinParagraphs', firstId: ids[at]!, secondId: ids[at + 1]! },
        { op: 'insertText', paragraphId: ids[at]!, offset: 0, text: 'x' },
      ] as const;
      const marked = {
        op: 'insertText',
        paragraphId: ids[at]!,
        offset: 0,
        text: 'new',
        revision: { author: 'A', date: '2026-01-01T00:00:00Z' },
      } as const;
      const edited = applyTreeOp(part, step === 30 ? marked : edits[random(3)]!);
      if (!edited.ok) continue;
      part = edited.part;
      const cold: OoxmlPart = {
        ...part,
        root: JSON.parse(JSON.stringify(part.root)) as OoxmlElement,
      };
      expect(answers(part)).toEqual(answers(cold));
      for (const id of [ids[at]!, ids[at + 1]!, ids[at]!]) {
        const way: string[] = [];
        for (let node = parentNodeOf(cold, id); node; node = parentNodeOf(cold, node.id))
          way.push(node.id);
        expect(ancestorsOf(part, id).map((node) => node.id)).toEqual(way);
        // From a node on the way that is known already.
        if (way.length)
          expect(ancestorsOf(part, way[0]!).map((node) => node.id)).toEqual(way.slice(1));
      }
      if (step === 30) expect(mayHaveRevisionSite(part.root)).toBe(true);
      // A seed that some paragraph has already must find the same free value.
      for (const id of [...usedParaIds(cold.root)].slice(0, 3))
        expect(mintSplitParaId(id, part.root)).toBe(mintParaId(id, usedParaIds(cold.root)));
    }
  }
});
