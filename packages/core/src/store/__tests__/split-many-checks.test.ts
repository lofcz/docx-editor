// The breaks of one paste are checked together. The answer has to be the one that each break gets
// alone, beside controls (w:sdt, CT_SdtRun, ECMA-376 Part 1, 17.5.2.31), fields, links and drawings.

import { describe, expect, test } from 'bun:test';
import {
  bodyStoryRoot,
  readOoxmlPart,
  storyParagraphs,
  type OoxmlParagraphNode,
  type OoxmlPart,
} from '../index.ts';
import { isValidXmlText } from '../package/sinks.ts';
import { paragraphLength } from '../store/tree-op-segments.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const control = (properties: string, content: string) =>
  `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const LOCKED = '<w:lock w:val="sdtContentLocked"/>';
const PIECES = [
  run('plain words'),
  run('pair \u{1F600} pair'),
  '<w:r><w:tab/></w:r>',
  '<w:r><w:br/></w:r>',
  control('', run('open control')),
  control(LOCKED, run('locked control')),
  control('<w:temporary/>', run('temporary')),
  control('', control(LOCKED, run('inner'))),
  `<w:hyperlink w:anchor="a">${run('a link')}</w:hyperlink>`,
  `<w:fldSimple w:instr=" DATE ">${run('today')}</w:fldSimple>`,
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
    `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('12')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
  `<w:ins w:id="1" w:author="A">${run('added')}</w:ins>`,
];

function partOf(body: string): OoxmlPart {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

function randomFrom(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

describe('the checks of many breaks', () => {
  test('refuse what a break alone is refused for', () => {
    const seen = new Map<string | null, number>();
    for (let seed = 1; seed <= 60; seed += 1) {
      const random = randomFrom(seed);
      const content = Array.from({ length: 4 }, () => PIECES[random(PIECES.length)]!).join('');
      const around = [undefined, '', LOCKED, '<w:temporary/>'][random(4)];
      const paragraph = `<w:p>${content}</w:p>`;
      const part = partOf(around === undefined ? paragraph : control(around, paragraph));
      const target = storyParagraphs(bodyStoryRoot(part)!)[0] as OoxmlParagraphNode;
      const check = (offsets: readonly number[]) =>
        validateTreeOp(part, { op: 'splitParagraphMany', paragraphId: target.id, offsets });
      const length = paragraphLength(target);
      const alone = Array.from({ length: length + 1 }, (_, offset) => check([offset]));
      for (let from = 0; from <= length; from += 1) {
        const offsets = Array.from({ length: length + 1 - from }, (_, at) => from + at);
        const refusals = alone.slice(from).filter((refusal) => refusal !== null);
        const refusal = check(offsets);
        // The locks are asked for all breaks first, so another break can give the reason.
        const isSame = refusals.length === 0 ? refusal === null : refusals.includes(refusal!);
        expect({ seed, from, refusal, refusals, isSame }).toMatchObject({ isSame: true });
        seen.set(refusal, (seen.get(refusal) ?? 0) + 1);
      }
    }
    for (const refusal of [null, 'locked', 'splits-surrogate-pair', 'indivisible-content'] as const)
      expect(seen.get(refusal) ?? 0).toBeGreaterThan(0);
  });

  test('a long text is judged as its characters are', () => {
    const random = randomFrom(7);
    const units = ['a', '\t', 'é', '\uD7FF', '\uE000', '\u{1F600}'];
    const bad = ['\u0001', '\u000B', '\uFFFE', '\uD83D', '\uDE00'];
    for (let round = 0; round < 400; round += 1) {
      const text = Array.from({ length: 40 + random(80) }, () => units[random(units.length)]!);
      if (round % 2) text.splice(random(text.length), 0, bad[random(bad.length)]!, ' ');
      const value = text.join('');
      const each = [...value].every((unit) => isValidXmlText(unit));
      expect({ value, valid: isValidXmlText(value) }).toEqual({ value, valid: each });
    }
  });
});
