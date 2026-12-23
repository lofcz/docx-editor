// A container that says no paragraph can leave its flow has the same flow with and without the
// removed paragraphs, and the section marks of a long body follow its edits.

import { describe, expect, test } from 'bun:test';
import {
  collectSectionPropertyNodes,
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { containerFlow } from '../container-flow.ts';
import { markIsFieldCode } from '../field-code-marks.ts';
import { mayHoldFieldCodeMarks, mayRemoveParagraphs } from '../flow-removals.ts';
import { numberingFlowBlocks } from '../hidden-paragraph-mark.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function load(body: string): OoxmlPart {
  const result = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}
const bodyOf = (part: OoxmlPart) => part.root.children[0] as OoxmlElement;

const text = '<w:p><w:r><w:t>text</w:t></w:r></w:p>';
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = '<w:r><w:instrText> IF 1 = 1 </w:instrText></w:r>';
const result = '<w:r><w:t>shown</w:t></w:r>';
const revised = (kind: 'ins' | 'del', content: string) =>
  `<w:${kind} w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">${content}</w:${kind}>`;
const hidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>';
const control = (content: string) => `<w:sdt><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

describe('paragraphs that can leave the flow', () => {
  const cases: readonly [name: string, body: string, removes: boolean, inProposed: boolean][] = [
    ['plain text', text + text, false, false],
    ['a hidden mark', hidden + text, true, true],
    ['a hidden mark in a control', control(text + hidden + text) + text, true, true],
    [
      'a field inside one paragraph',
      `<w:p>${char('begin')}${code}${char('separate')}${result}${char('end')}</w:p>${text}`,
      false,
      false,
    ],
    [
      'a field result over two paragraphs',
      `<w:p>${char('begin')}${code}${char('separate')}${result}</w:p><w:p>${char('end')}</w:p>`,
      false,
      false,
    ],
    [
      'field codes over three paragraphs',
      `<w:p>${char('begin')}${code}</w:p><w:p>${code}</w:p><w:p>${char('end')}</w:p>${text}`,
      true,
      true,
    ],
    ['a tracked change', `<w:p>${revised('del', result)}</w:p>${text}`, false, true],
  ];
  test.each(cases)('%s', (_name, body, removes, inProposed) => {
    const { children } = bodyOf(load(body));
    expect(mayRemoveParagraphs(children, 'all-markup')).toBe(removes);
    expect(mayRemoveParagraphs(children, 'proposed')).toBe(inProposed);
    for (const mode of ['all-markup', 'proposed', 'original'] as const) {
      if (mayRemoveParagraphs(children, mode)) continue;
      const flow = containerFlow(children, mode);
      expect(numberingFlowBlocks(flow)).toBe(flow);
    }
  });

  test('the marks inside field codes are found, and nothing is asked without open codes', () => {
    const part = load(
      `${text}<w:p>${char('begin')}${code}</w:p><w:p>${code}</w:p><w:p>${char('end')}</w:p>`
    );
    const ids = bodyOf(part).children.map(({ id }) => id);
    expect(ids.map((id) => markIsFieldCode(part, id))).toEqual([false, true, true, false]);
    expect(mayHoldFieldCodeMarks(bodyOf(load(text + text)).children)).toBe(false);
  });
});

test('section marks follow splits and joins of a long body', () => {
  const mark = '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>';
  let part = load(text.repeat(90) + mark + text.repeat(20) + mark + '<w:sectPr/>');
  /** The answer for the same children in a list that no edit made. */
  const fresh = () => {
    const body = bodyOf(part);
    const copy = { ...body, children: [...body.children] } as OoxmlElement;
    return collectSectionPropertyNodes({ ...part.root, children: [copy] } as OoxmlElement);
  };
  const edit = (op: Parameters<typeof applyTreeOp>[1]) => {
    const edited = applyTreeOp(part, op);
    if (!edited.ok) throw new Error(edited.reason);
    part = edited.part;
    expect(collectSectionPropertyNodes(part.root)).toEqual(fresh());
  };
  expect(collectSectionPropertyNodes(part.root)).toHaveLength(3);
  for (const at of [3, 95, 60]) {
    const ids = () => bodyOf(part).children.map(({ id }) => id);
    edit({ op: 'splitParagraph', paragraphId: ids()[at]!, offset: 2 });
    edit({ op: 'joinParagraphs', firstId: ids()[at]!, secondId: ids()[at + 1]! });
  }
  const last = bodyOf(part).children.at(-2)!.id;
  // The mark goes on with the second half, so the story ends with a section again.
  edit({ op: 'splitParagraph', paragraphId: last, offset: 0 });
  expect(collectSectionPropertyNodes(part.root)).toHaveLength(3);
});
