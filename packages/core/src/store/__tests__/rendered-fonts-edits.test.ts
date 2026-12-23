// The fonts of a long body and of a long table, after each of many edits: the answer that follows
// the edits is the answer for a copy of the tree that shares no node with it.

import { expect, test } from 'bun:test';
import { insertChildren, removeNode, replaceNode } from '../package/ooxml-edit.ts';
import { readOoxmlPart, type OoxmlElement, type OoxmlNode } from '../package/ooxml-tree.ts';
import { collectRenderedFontFamilyCandidates } from '../package/rendered-fonts.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const THEME = {
  major: 'Major Face',
  minor: 'Minor Face',
  majorEastAsia: null,
  minorEastAsia: null,
  majorBidi: null,
  minorBidi: null,
};
const FACES = ['Alpha', 'Beta', 'beta', 'Gamma', 'Delta', 'Epsilon'];

const paragraph = (text: string, face?: string) => {
  const fonts = face ? `<w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr>` : '';
  return `<w:p><w:r>${fonts}<w:t>${text}</w:t></w:r></w:p>`;
};
function partOf(body: string) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const copyOf = <Node extends OoxmlNode>(node: Node): Node =>
  ({
    ...node,
    id: `copy ${node.id}`,
    ...(node.kind === 'textValue' ? {} : { children: node.children.map(copyOf) }),
  }) as Node;
const paragraphsIn = (node: OoxmlNode): OoxmlElement[] =>
  node.kind === 'textValue'
    ? []
    : node.kind === 'paragraph'
      ? [node]
      : node.children.flatMap(paragraphsIn);

for (const seed of [1, 2, 3])
  test(`random edits, seed ${seed}`, () => {
    let state = seed;
    const random = (below: number): number => {
      state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
      return Math.floor((state / 0x80000000) * below);
    };
    const row = (at: number) => `<w:tr><w:tc>${paragraph(`cell ${at}`)}</w:tc></w:tr>`;
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${Array.from({ length: 80 }, (_, at) => row(at)).join('')}</w:tbl>`;
    let part = partOf(
      Array.from({ length: 200 }, (_, at) => (at === 90 ? table : paragraph(`p${at}`))).join('')
    );
    const donors = [undefined, ...FACES].map(
      (face, at) => paragraphsIn(partOf(paragraph(`new ${at}`, face)).root)[0]!
    );
    const answers = new Set<string>();
    for (let edit = 0; edit < 120; edit += 1) {
      const all = paragraphsIn(part.root);
      const old = all[random(all.length)]!;
      const now = { ...copyOf(donors[random(3) === 0 ? random(donors.length) : 0]!) };
      const body = part.root.children[0] as OoxmlElement;
      const kind = random(3);
      const defer = { deferValidation: true };
      const result =
        kind === 0
          ? insertChildren(part, body.id, random(body.children.length), [now], defer)
          : kind === 1 && body.children.includes(old)
            ? removeNode(part, old.id, defer)
            : replaceNode(part, old.id, { ...now, id: old.id } as OoxmlNode, defer);
      if (!result.ok) throw new Error(JSON.stringify(result.issues));
      ({ part } = result);
      const answer = collectRenderedFontFamilyCandidates([part.root], null, THEME);
      expect(answer).toEqual(collectRenderedFontFamilyCandidates([copyOf(part.root)], null, THEME));
      answers.add(answer.direct.join());
    }
    expect(answers.size).toBeGreaterThan(5);
  });
