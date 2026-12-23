import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { zipSync, strToU8 } from 'fflate';
import {
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '../../store/package/ooxml-tree.ts';
import { numberingFlowBlocks } from '../../layout/hidden-paragraph-mark.ts';
import { enumerateDocumentSections } from '../../layout/section-properties.ts';
import { paragraphMergeGroupOf, storyBlocks } from '../../layout/story-roots.ts';
import { bodyParagraphSection } from '../../store/package/paragraph-section.ts';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { bodySectionIndexOf } from '../section-scope.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

/** Every paragraph's section from a walk over the sections of the layout. */
function buildBodyParagraphSectionIndex(part: OoxmlPart): ReadonlyMap<string, number> {
  const map = new Map<string, number>();
  const collect = (node: OoxmlNode, section: number): void => {
    if (node.kind === 'textValue') return;
    if (node.kind === 'paragraph') {
      for (const { id } of paragraphMergeGroupOf(node)?.members ?? [node])
        if (!map.has(id)) map.set(id, section);
      return;
    }
    for (const child of node.children) collect(child, section);
  };
  const blocks = storyBlocks(part);
  // A paragraph a hidden mark took out of the flow is in the section of the block after it.
  const all = numberingFlowBlocks(blocks);
  let cursor = 0;
  enumerateDocumentSections(part).forEach(({ blockStart, blockEndExclusive }, section) => {
    for (const block of blocks.slice(blockStart, blockEndExclusive)) {
      while (cursor < all.length && all[cursor] !== block) collect(all[cursor++]!, section);
      cursor += 1;
      collect(block, section);
    }
  });
  return map;
}

test('a recovered forward-join source receives the survivor section after a warm empty lookup', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const bytes = docxFromBody(
    '<w:p><w:pPr><state:joined xmlns:state="urn:docx-editor.dev:review:retired-paragraph:1"/></w:pPr></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="10000" w:h="12000"/></w:sectPr></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>' +
      para('Tail')
  );
  const opened = mountPaginatedSurface(container, bytes);
  if (!opened.ok) throw new Error(opened.reason);
  try {
    const root = opened.surface.session.part().root.children.find((node) => node.kind === 'body');
    if (!root || root.kind === 'textValue') throw new Error('Missing body');
    const source = root.children[0]!.id,
      target = root.children[1]!.id;
    expect(bodySectionIndexOf(opened.surface.session, target)).toBe(0);
    expect(bodySectionIndexOf(opened.surface.session, source)).toBeNull();
    opened.surface.session.applyTreeOps([
      { op: 'insertText', paragraphId: source, offset: 0, text: 'Peer' },
    ]);
    expect(bodySectionIndexOf(opened.surface.session, source)).toBe(0);
    expect(bodySectionIndexOf(opened.surface.session, target)).toBe(0);
    opened.surface.session.applyTreeOps([
      { op: 'insertText', paragraphId: source, offset: 0, text: 'More' },
    ]);
    expect(bodySectionIndexOf(opened.surface.session, source)).toBe(0);
  } finally {
    opened.surface.destroy();
    container.remove();
  }
});

const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const sect = (w: string, type?: string) =>
  `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="${w}" w:h="16838"/></w:sectPr>`;
const breakPara = (w: string, type?: string) => `<w:p><w:pPr>${sect(w, type)}</w:pPr></w:p>`;

function docxFromBody(body: string): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
  });
}

function load(body: string): OoxmlPart {
  const result = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

describe('body paragraph section index parity', () => {
  test('matches the walk oracle on multi-section fixtures', () => {
    const body = `${para('s0-a')}${breakPara('12240')}${para('s1-a')}${breakPara('15840')}${para('s2-a')}`;
    const part = load(body);
    const oracle = buildBodyParagraphSectionIndex(part);
    const container = document.createElement('div');
    document.body.append(container);
    const opened = mountPaginatedSurface(container, docxFromBody(body), {
      scale: 1,
    });
    if (!opened.ok) throw new Error(opened.reason);
    try {
      for (const [paragraphId, sectionIndex] of oracle) {
        expect(bodySectionIndexOf(opened.surface.session, paragraphId)).toBe(sectionIndex);
      }
    } finally {
      opened.surface.destroy();
      container.remove();
    }
  });

  test('maps a paragraph a hidden mark removes from the flow to the next section', () => {
    const hidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>';
    const body = `${para('s0-a')}${breakPara('12240')}${hidden}${hidden}${para('s1-a')}`;
    const part = load(body);
    const paragraphs = part.root.children[0]!.children.filter(
      (child) => child.kind === 'paragraph'
    );
    const oracle = buildBodyParagraphSectionIndex(part);
    expect(paragraphs.map((paragraph) => oracle.get(paragraph.id))).toEqual([0, 0, 1, 1, 1]);

    const container = document.createElement('div');
    document.body.append(container);
    const opened = mountPaginatedSurface(container, docxFromBody(body), { scale: 1 });
    if (!opened.ok) throw new Error(opened.reason);
    try {
      expect(bodySectionIndexOf(opened.surface.session, paragraphs[2]!.id)).toBe(1);
    } finally {
      opened.surface.destroy();
      container.remove();
    }
  });

  test('returns null for ids that are no body paragraph', () => {
    const part = load(`${para('one')}${para('two')}`);
    const body = part.root.children[0] as OoxmlElement;
    for (const id of ['/word/header1.xml#missing', body.id, body.children[0]!.id + '.0'])
      expect(bodyParagraphSection(part, id)).toBeNull();
  });

  test('edits in sections, tables and controls keep the answers of the walk', () => {
    const cell = `<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>${para('cell')}</w:tc></w:tr></w:tbl>`;
    const control = (inside: string) => `<w:sdt><w:sdtContent>${inside}</w:sdtContent></w:sdt>`;
    let part = load(
      para('a').repeat(70) +
        breakPara('12240') +
        cell +
        control(para('in') + breakPara('15840') + control(para('deep'))) +
        para('b').repeat(20)
    );
    const check = () => {
      const oracle = buildBodyParagraphSectionIndex(part);
      expect(new Set(oracle.values())).toEqual(new Set([0, 1, 2]));
      for (const [id, section] of oracle) expect(bodyParagraphSection(part, id)).toBe(section);
      return [...oracle.keys()];
    };
    for (const at of [3, 71, 72, 74, 80]) {
      const paragraphId = check()[at]!;
      for (const op of [
        { op: 'splitParagraph', paragraphId, offset: 0 },
        { op: 'insertText', paragraphId, offset: 0, text: 'x' },
      ] as const) {
        const edited = applyTreeOp(part, op);
        if (!edited.ok) throw new Error(edited.reason);
        part = edited.part;
        check();
      }
    }
  });

  test('a lookup after an edit reads no paragraph far from it', () => {
    const part = load(para('text').repeat(2_000));
    const body = part.root.children[0] as OoxmlElement;
    let reads = 0;
    const watched = new Proxy(body.children[7]!, {
      get(target, property, receiver) {
        reads += 1;
        return Reflect.get(target, property, receiver);
      },
    });
    let current: OoxmlPart = {
      ...part,
      root: {
        ...part.root,
        children: [{ ...body, children: body.children.with(7, watched) }],
      } as OoxmlElement,
    };
    const paragraphId = body.children[1_500]!.id;
    expect(bodyParagraphSection(current, paragraphId)).toBe(0);
    for (const op of [
      { op: 'insertText', paragraphId, offset: 0, text: 'w' },
      { op: 'splitParagraph', paragraphId, offset: 2 },
    ] as const) {
      const edited = applyTreeOp(current, op);
      if (!edited.ok) throw new Error(edited.reason);
      current = edited.part;
      reads = 0;
      expect(bodyParagraphSection(current, paragraphId)).toBe(0);
      expect(reads).toBe(0);
    }
  });
});
