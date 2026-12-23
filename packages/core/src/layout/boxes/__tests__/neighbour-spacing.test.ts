// The facts of three neighbours give the spaces that the flow resolves over all its blocks.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement, type OoxmlPart } from '@docx-editor.dev/core/store';
import type { OoxmlProperty } from '../../../store/store/tree-op-types.ts';
import {
  contextualParagraphSpacing,
  flowNeighbourStyle,
} from '../../contextual-paragraph-spacing.ts';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { resolveListAutoSpacing } from '../../list-auto-spacing.ts';
import { buildNumberingIndex } from '../../numbering-index.ts';
import { paragraphSpacing } from '../../paragraph-style.ts';
import type { PreparedBlock, SectionPrepass } from '../../section-prepass-types.ts';
import { buildStyleCascadeTable, type StyleCascadeTable } from '../../style-cascade.ts';
import { tableOpening } from '../../table-opening.ts';
import {
  paragraphOwnSpacing,
  spaceBeside,
  tableSpacingFacts,
  type OwnSpacing,
} from '../neighbour-spacing.ts';
import { profileChange } from '../profile-change.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function readPart(xml: string, name = '/word/document.xml'): OoxmlPart {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const root = (xml: string): OoxmlElement => readPart(xml, '/word/styles.xml').root;

/** What each paragraph takes when it reads the blocks beside it. */
function flowSpaces(
  blocks: readonly PreparedBlock[],
  styles: StyleCascadeTable | undefined
): ({ before: number; after: number } | null)[] {
  return blocks.map((block, at) =>
    block.kind === 'table'
      ? null
      : contextualParagraphSpacing(
          block.spacing,
          block.contextualSpacing,
          block.styleId,
          flowNeighbourStyle(block.paragraph, -1, blocks[at - 1], styles),
          flowNeighbourStyle(block.paragraph, 1, blocks[at + 1], styles)
        )
  );
}

function factSpaces(
  blocks: readonly PreparedBlock[],
  styles: StyleCascadeTable | undefined
): ({ before: number; after: number } | null)[] {
  const facts = blocks.map((block): OwnSpacing =>
    block.kind === 'paragraph'
      ? paragraphOwnSpacing(block, undefined, styles)
      : {
          spaceBefore: 0,
          spaceAfter: 0,
          spacing: tableSpacingFacts(
            block.table && (block.opening ?? tableOpening(block.table)),
            false,
            styles
          ),
        }
  );
  const settings = {
    spacesAddUp: styles?.fixedParagraphSpacing === true,
    opensDocument: false,
  };
  return blocks.map((block, at) =>
    block.kind === 'table' ? null : spaceBeside(facts[at - 1], facts[at]!, facts[at + 1], settings)
  );
}

describe('the space between neighbours', () => {
  test('is that of the flow, for any run of blocks', () => {
    let seed = 11;
    const pick = <T>(of: readonly T[]): T => of[(seed = (seed * 48271) % 2147483647) % of.length]!;
    const spacings: readonly OoxmlProperty[][] = [
      [],
      [{ localName: 'spacing', attributes: { before: '240', after: '100' } }],
      [{ localName: 'spacing', attributes: { before: '60', after: '300' } }],
      [{ localName: 'spacing', attributes: { beforeAutospacing: '1', afterAutospacing: '1' } }],
      [{ localName: 'spacing', attributes: { before: '100', afterAutospacing: '1' } }],
    ];
    const block = (fixedAutoSpacing: boolean): PreparedBlock => {
      if (pick([0, 0, 0, 0, 1])) return { kind: 'table', key: '' } as unknown as PreparedBlock;
      const props = pick(spacings);
      const list = pick([undefined, undefined, '1', '1', '2']);
      return {
        kind: 'paragraph',
        props,
        spacing: paragraphSpacing(props, { fixedAutoSpacing }),
        contextualSpacing: pick([false, true]),
        styleId: pick([null, 'List', 'List', 'Body']),
        ...(list ? { listItem: { numId: list } } : {}),
        paragraph: { kind: 'paragraph', children: [] },
      } as unknown as PreparedBlock;
    };
    for (const fixedParagraphSpacing of [false, true])
      for (let run = 0; run < 400; run += 1) {
        const styles = { styles: new Map(), fixedParagraphSpacing } as unknown as StyleCascadeTable;
        const blocks = resolveListAutoSpacing(
          Array.from({ length: 12 }, () => block(fixedParagraphSpacing)),
          undefined,
          styles
        );
        expect(factSpaces(blocks, styles)).toEqual(flowSpaces(blocks, styles));
      }
  });

  test('another style of a hidden paragraph gives the kept one another box and another space', () => {
    const session = createLayoutSession();
    const styles = buildStyleCascadeTable(
      root(
        `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:spacing w:before="200" w:after="160"/><w:contextualSpacing/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style></w:styles>`
      )
    );
    const document = (hiddenStyle: string) =>
      readPart(
        `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Above</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="${hiddenStyle}"/><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>` +
          '<w:p><w:pPr><w:pStyle w:val="Clause"/></w:pPr><w:r><w:t>Kept</w:t></w:r></w:p></w:body></w:document>'
      );
    const kept = (part: OoxmlPart, revision: number) => {
      layoutSemanticDocument(part, revision, {
        measurer: createFixedMeasurer(6, 14),
        styleCascade: styles,
        session,
      });
      const { prepared } = session.prepass as SectionPrepass;
      const [above, block] = prepared.map((entry) => {
        if (entry.kind !== 'paragraph') throw new Error('no paragraph');
        return session.boxes!.paragraphs.boxOf(entry);
      });
      const settings = { spacesAddUp: false, opensDocument: false };
      return {
        box: block!,
        space: spaceBeside(above!.profile.rules, block!.profile.rules, undefined, settings),
      };
    };
    const first = document('Clause');
    const same = kept(first, 1);
    expect(same.space.before).toBe(0);
    const paragraph = first.root.children[0] as OoxmlElement;
    const other = document('Other');
    // The kept paragraph is the same node; only the hidden one has another style.
    const body = {
      ...paragraph,
      children: paragraph.children.map((child, at) =>
        at === 1 ? (other.root.children[0] as OoxmlElement).children[1]! : child
      ),
    } as OoxmlElement;
    const changed = kept({ ...first, root: { ...first.root, children: [body] } } as OoxmlPart, 2);
    expect(changed.box).not.toBe(same.box);
    expect(changed.space.before).toBe(10);
    expect(profileChange(same.box.profile, changed.box.profile)).toBe('different');
  });

  test('is that of the flow with hidden marks, joined paragraphs, lists and tables', () => {
    const part = (name: string, xml: string): OoxmlPart => {
      const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
      if (!read.ok) throw new Error(read.reason);
      return read.part;
    };
    const AUTO = '<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>';
    const p = (text: string, properties = '') =>
      `<w:p><w:pPr>${properties}</w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
    const item = (text: string, list = 1) =>
      p(text, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${list}"/></w:numPr>${AUTO}`);
    const clause = (text: string, more = '') => p(text, `<w:pStyle w:val="Clause"/>${more}`);
    const vanish = '<w:rPr><w:vanish/></w:rPr>';
    const separator = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';
    const table = (text: string) =>
      `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${text}</w:tc></w:tr></w:tbl>`;
    const document = part(
      '/word/document.xml',
      `<w:document xmlns:w="${W}"><w:body>` +
        [
          item('One'),
          item('Two'),
          item('Other list', 2),
          clause('A'),
          clause('B'),
          clause('', vanish),
          p('After a hidden mark'),
          clause('Joined', separator),
          p('with this one', AUTO),
          clause('C'),
          table(clause('In a cell')),
          clause('D'),
          p('Plain', AUTO),
          item('Three'),
          clause('', vanish),
          item('Four'),
        ].join('') +
        '</w:body></w:document>'
    );
    const styles = buildStyleCascadeTable(
      part(
        '/word/styles.xml',
        `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
          '<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="200" w:after="160"/><w:contextualSpacing/></w:pPr></w:style></w:styles>'
      ).root
    );
    const numberingIndex = buildNumberingIndex(
      part(
        '/word/numbering.xml',
        `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>` +
          '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
      ).root
    );
    const session = createLayoutSession();
    layoutSemanticDocument(document, 1, {
      measurer: createFixedMeasurer(6, 14),
      styleCascade: styles,
      numberingIndex,
      session,
    });
    const { prepared } = session.prepass as SectionPrepass;
    expect(prepared.length).toBeGreaterThan(10);
    const spaces = factSpaces(prepared, styles);
    // The pass keeps the blocks as they are on their own. The spacing of a list is their neighbours'.
    expect(spaces).toEqual(flowSpaces(resolveListAutoSpacing(prepared, undefined, styles), styles));
    // The runs are not trivial: some spaces go and some stay.
    expect(spaces.some((space) => space?.before === 0)).toBe(true);
    expect(spaces.some((space) => (space?.before ?? 0) > 0)).toBe(true);
  });
});
