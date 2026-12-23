// A keystroke makes a new story root whose children are the previous objects but the edited
// paragraph. The story's block list is carried from the previous one with that paragraph's
// block swapped in, and must equal the list built from scratch, with what list numbering
// reads alongside it.

import { describe, expect, test } from 'bun:test';
import { ChildFinder } from '../../store/package/child-edits.ts';
import { readOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { replaceChildren } from '../../store/package/ooxml-edit.ts';
import { detectBodyTocs } from '../../store/package/toc-detect.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { numberingFlowBlocks } from '../hidden-paragraph-mark.ts';
import { paragraphSectionIndexOf } from '../note-paragraph-section-index.ts';
import { enumerateDocumentSectionsBounded } from '../section-properties.ts';
import { storyBlockChange, storyBlocks } from '../story-roots.ts';
import { paragraphsWithOrdinaryMoves } from '../../store/store/revision-move-ranges.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function part(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const numbered = (text: string) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** An empty numbered paragraph whose mark is hidden: it leaves the flow, and still counts. */
const hiddenNumbered =
  '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>';
/** A complex field that begins and ends in its paragraph. */
const pageReference =
  '<w:p><w:r><w:t>see page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText> PAGEREF _Ref1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const plain = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** The same tree, every node a new object: no cache can answer for it. */
function cold(source: OoxmlPart): OoxmlPart {
  return { ...source, root: JSON.parse(JSON.stringify(source.root)) as OoxmlNode };
}

const ids = (blocks: readonly { readonly id: string }[]) => blocks.map((block) => block.id);

function watchFirstBlock(source: OoxmlPart) {
  const body = source.root.children.find((node) => node.kind === 'body') as OoxmlElement;
  let siblingReads = 0;
  const watched = new Proxy(body.children[0]!, {
    get(target, property, receiver) {
      if (property === 'kind') siblingReads += 1;
      return Reflect.get(target, property, receiver);
    },
  });
  const watchedPart: OoxmlPart = {
    ...source,
    root: {
      ...source.root,
      children: source.root.children.map((node) =>
        node === body
          ? {
              ...body,
              children: [watched, ...body.children.slice(1)],
            }
          : node
      ),
    },
  };
  return { part: watchedPart, reads: () => siblingReads };
}

describe('story blocks after a keystroke', () => {
  test('typing keeps section marks and splitting shifts only the later boundaries', () => {
    const section = '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>';
    const original = part(
      plain('one') +
        section +
        plain('two') +
        plain('middle') +
        plain('three') +
        section +
        plain('last') +
        '<w:sectPr/>'
    );
    const blocks = storyBlocks(original);
    const initial = enumerateDocumentSectionsBounded(original);
    const middle = blocks[3]!.id;
    const edited = applyTreeOp(original, {
      op: 'insertText',
      paragraphId: middle,
      offset: 2,
      text: 'x',
    });
    if (!edited.ok) throw Error(edited.reason);
    const typed = enumerateDocumentSectionsBounded(edited.part);
    expect(typed).toBe(initial);
    const session = {};
    const scope = [blocks[0]!, blocks[4]!, blocks[6]!].map(({ id }) => ({ paragraphId: id }));
    const index = (source: OoxmlPart, refs?: typeof scope) =>
      paragraphSectionIndexOf(
        source,
        enumerateDocumentSectionsBounded(source).sections,
        'all-markup',
        undefined,
        session,
        undefined,
        undefined,
        refs
      );
    const old = index(edited.part, scope);
    const split = applyTreeOp(edited.part, {
      op: 'splitParagraph',
      paragraphId: middle,
      offset: 2,
    });
    if (!split.ok) throw Error(split.reason);
    const after = enumerateDocumentSectionsBounded(split.part);
    const owners = index(split.part, scope);
    expect(scope.map((ref) => owners.get(ref.paragraphId))).toEqual([0, 1, 2]);
    expect(owners.size).toBe(scope.length);
    expect(after.sections.map((s) => [s.blockStart, s.blockEndExclusive])).toEqual([
      [0, 2],
      [2, 7],
      [7, 8],
    ]);
    expect(after).toEqual(enumerateDocumentSectionsBounded(cold(split.part)));
    const tail = storyBlocks(split.part)[4]!.id;
    expect(old.has(tail)).toBe(false);
    expect(index(split.part).get(tail)).toBe(1);
    expect(index(split.part).size).toBe(blocks.length + 1);
  });

  test('a split keeps the surrounding flow and numbering, including a removed mark', () => {
    for (const [prefix, left] of [
      [plain('first'), plain('left')],
      [hiddenNumbered + plain('first'), plain('left')],
      [plain('first'), pageReference],
    ]) {
      const watched = watchFirstBlock(
        part(prefix + left! + numbered('middle') + plain('right') + plain('last'))
      );
      const source = watched.part;
      const before = storyBlocks(source);
      const edited = applyTreeOp(source, {
        op: 'splitParagraph',
        paragraphId: before[2]!.id,
        offset: 3,
      });
      if (!edited.ok) throw Error(edited.reason);
      // Isolate the flow walk from the independent TOC lookup on the new part.
      detectBodyTocs(edited.part);
      const reads = watched.reads();
      const carried = storyBlocks(edited.part);
      expect(watched.reads()).toBe(reads);
      expect(carried.length).toBe(before.length + 1);
      expect(carried[1]).toBe(before[1]);
      expect(carried[4]).toBe(before[3]);
      const fresh = storyBlocks(cold(edited.part));
      expect(carried).toEqual(fresh);
      expect(numberingFlowBlocks(carried)).toEqual(numberingFlowBlocks(fresh));
    }
  });

  test('an Enter after an undone Enter reads no other paragraph, nor do two changes', () => {
    const watched = watchFirstBlock(
      part(Array.from({ length: 90 }, (_, at) => plain(`text ${at}`)).join(''))
    );
    const source = watched.part;
    const before = storyBlocks(source);
    const apply = (of: OoxmlPart, op: Parameters<typeof applyTreeOp>[1]): OoxmlPart => {
      const result = applyTreeOp(of, op);
      if (!result.ok) throw Error(result.reason);
      return result.part;
    };
    const split = (of: OoxmlPart, at: number) =>
      apply(of, { op: 'splitParagraph', paragraphId: before[at]!.id, offset: 3 });
    const typed = (of: OoxmlPart, at: number) =>
      apply(of, { op: 'insertText', paragraphId: before[at]!.id, offset: 0, text: 'x' });
    const versions: OoxmlPart[] = [];
    const read = (version: OoxmlPart, length: number): void => {
      detectBodyTocs(version);
      const reads = watched.reads();
      expect(storyBlocks(version)).toHaveLength(length);
      expect(watched.reads()).toBe(reads);
      versions.push(version);
    };
    read(split(source, 40), 91);
    read(source, 90);
    read(split(source, 40), 91);
    // Without the undone version in between, the next one has as many children, and others.
    read(split(source, 20), 91);
    read(typed(split(split(source, 60), 30), 70), 92);
    for (const version of versions)
      expect(storyBlocks(version)).toEqual(storyBlocks(cold(version)));
  });

  test('keep the paragraphs a hidden mark took out of the flow in the numbering list', () => {
    const before = part(
      numbered('one') + hiddenNumbered + numbered('two') + plain('typed here') + plain('end')
    );
    const first = storyBlocks(before);
    expect(numberingFlowBlocks(first).length).toBe(first.length + 1);
    const typed = first.findIndex((block) => JSON.stringify(block).includes('typed here'));
    const typedId = first[typed]!.id;
    const edited = applyTreeOp(before, {
      op: 'insertText',
      paragraphId: typedId,
      offset: 5,
      text: 'x',
    });
    if (!edited.ok) throw new Error('edit refused');
    const carried = storyBlocks(edited.part);
    expect(carried).not.toBe(first);
    expect(carried[0]).toBe(first[0]);
    const fresh = storyBlocks(cold(edited.part));
    expect(ids(carried)).toEqual(ids(fresh));
    expect(ids(numberingFlowBlocks(carried))).toEqual(ids(numberingFlowBlocks(fresh)));
  });
});

describe('story blocks after an edit to a table of contents field', () => {
  const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const begin =
    '<w:p>' +
    field('begin') +
    '<w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>' +
    field('separate') +
    '<w:r><w:t>entry</w:t></w:r></w:p>';
  // A style separator: its hidden mark joins the next paragraph, unless a TOC holds it.
  const separator =
    '<w:p><w:pPr><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>';

  test('lay the neighbours out again when the field changes', () => {
    const before = part(
      begin + separator + plain('after') + `<w:p>${field('end')}</w:p>` + plain('tail')
    );
    const first = storyBlocks(before);
    const without = part(begin + separator + plain('after') + plain('x') + plain('tail'));
    const body = (source: OoxmlPart) =>
      source.root.children.find((child) => child.kind === 'body') as OoxmlElement;
    const children = [...body(before).children];
    const replacement = body(without).children[3]!;
    expect(replacement.id).toBe(children[3]!.id);
    children[3] = replacement;
    const edited: OoxmlPart = {
      ...before,
      root: {
        ...(before.root as OoxmlElement),
        children: before.root.children.map((child) =>
          child.kind === 'body' ? { ...child, children } : child
        ),
      } as OoxmlNode,
    };
    const carried = storyBlocks(edited);
    const fresh = storyBlocks(cold(edited));
    expect(fresh.length).toBe(first.length - 1);
    expect(ids(carried)).toEqual(ids(fresh));
  });
});

describe('story blocks inside content controls', () => {
  const control = (inside: string) =>
    `<w:sdt><w:sdtPr/><w:sdtContent>${inside}</w:sdtContent></w:sdt>`;

  test('typing and Enter in one control read no paragraph of another', () => {
    const source = watchFirstBlock(
      part(
        plain('watched') +
          control(plain('title') + control(plain('label')) + plain('typed') + plain('below')) +
          control(plain('other'))
      )
    );
    const before = storyBlocks(source.part);
    const typedId = before.find((block) => JSON.stringify(block).includes('typed'))!.id;
    const typed = applyTreeOp(source.part, {
      op: 'insertText',
      paragraphId: typedId,
      offset: 2,
      text: 'x',
    });
    if (!typed.ok) throw Error(typed.reason);
    detectBodyTocs(typed.part);
    let reads = source.reads();
    const carried = storyBlocks(typed.part);
    expect(source.reads()).toBe(reads);
    // The paragraph stands after a control, so it has no paragraph above it there.
    const split = applyTreeOp(typed.part, {
      op: 'splitParagraph',
      paragraphId: typedId,
      offset: 3,
    });
    if (!split.ok) throw Error(split.reason);
    detectBodyTocs(split.part);
    reads = source.reads();
    const longer = storyBlocks(split.part);
    expect(source.reads()).toBe(reads);
    // A cold read takes the place of the last list, so it comes after both.
    expect(carried).toEqual(storyBlocks(cold(typed.part)));
    expect(longer).toEqual(storyBlocks(cold(split.part)));
    expect(longer.length).toBe(before.length + 1);
  });

  test('random edits give the list of a story nobody read before', () => {
    let state = 7;
    const next = (below: number): number => {
      state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
      return Math.floor((state / 0x80000000) * below);
    };
    const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const separator =
      '<w:p><w:pPr><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:pPr><w:r><w:t>run in</w:t></w:r></w:p>';
    const blocks = (count: number, depth: number): string =>
      Array.from({ length: count }, () => {
        const kind = next(16);
        if (kind < 4 && depth < 4) return control(blocks(1 + next(4), depth + 1));
        if (kind === 4) return hiddenNumbered;
        if (kind === 5) return separator;
        if (kind === 6) return numbered('item');
        if (kind === 7) return '<w:p/>';
        if (kind === 8)
          return `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${plain('cell')}</w:tc></w:tr></w:tbl>`;
        if (kind === 10) return pageReference;
        if (kind === 9 && next(3) === 0)
          return `<w:p>${field('begin')}<w:r><w:instrText> TOC </w:instrText></w:r></w:p>${plain('entry')}<w:p>${field('separate')}${field('end')}</w:p>`;
        return plain('text');
      }).join('');
    for (let document = 0; document < 40; document += 1) {
      let source = part(plain('start') + blocks(8, 0) + plain('end'));
      storyBlocks(source);
      const versions: OoxmlPart[] = [];
      for (let step = 0; step < 25; step += 1) {
        const shown = storyBlocks(source).filter(({ kind }) => kind === 'paragraph');
        const at = next(shown.length - 1);
        const paragraphId = shown[at]!.id;
        const edited = applyTreeOp(
          source,
          next(3) === 0
            ? { op: 'splitParagraph', paragraphId, offset: 0 }
            : next(4) === 0
              ? { op: 'joinParagraphs', firstId: paragraphId, secondId: shown[at + 1]!.id }
              : { op: 'insertText', paragraphId, offset: 0, text: 'x' }
        );
        if (!edited.ok) continue;
        source = edited.part;
        storyBlocks(source);
        versions.push(source);
      }
      // A cold read takes the place of the last list, so all of them come after the edits.
      for (const version of versions) {
        const carried = storyBlocks(version);
        const fresh = storyBlocks(cold(version));
        expect(ids(carried)).toEqual(ids(fresh));
        expect(carried).toEqual(fresh);
        expect(ids(numberingFlowBlocks(carried))).toEqual(ids(numberingFlowBlocks(fresh)));
      }
    }
  });
});

describe('story blocks after a run of blocks is replaced', () => {
  test('any run in any container gives the list of a story nobody read before', () => {
    let state = 99;
    const next = (below: number): number => {
      state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
      return Math.floor((state / 0x80000000) * below);
    };
    const control = (inside: string) =>
      `<w:sdt><w:sdtPr/><w:sdtContent>${inside}</w:sdtContent></w:sdt>`;
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${plain('cell')}</w:tc></w:tr></w:tbl>`;
    const block = (depth: number): string => {
      const kind = next(24);
      if (kind < 4 && depth < 3)
        return control(Array.from({ length: 1 + next(3) }, () => block(depth + 1)).join(''));
      if (kind === 4) return hiddenNumbered;
      if (kind < 8) return table;
      if (kind === 8) return '<w:bookmarkEnd w:id="1"/>';
      if (kind === 9)
        return '<w:p><w:pPr><w:rPr><w:del w:id="5" w:author="A"/></w:rPr></w:pPr></w:p>';
      return plain('text');
    };
    let named = 0;
    const renamed = (node: OoxmlNode): OoxmlNode => {
      const id = `/word/document.xml#run:${(named += 1)}`;
      return node.kind === 'textValue'
        ? { ...node, id }
        : ({ ...node, id, children: node.children.map(renamed) } as OoxmlNode);
    };
    const bodyOf = (source: OoxmlPart) => source.root.children[0] as OoxmlElement;
    let carriedLists = 0;
    for (let document = 0; document < 60; document += 1) {
      let source = part(Array.from({ length: 2 + next(8) }, () => block(0)).join(''));
      storyBlocks(source);
      const versions: OoxmlPart[] = [];
      let read = storyBlocks(source);
      for (let step = 0; step < 14; step += 1) {
        // An undo goes on from any earlier version.
        if (next(5) === 0 && versions.length > 0) {
          source = versions[next(versions.length)]!;
          read = storyBlocks(source);
        }
        const containers: OoxmlElement[] = [bodyOf(source)];
        for (const container of containers)
          for (const child of container.children)
            if (child.kind === 'contentControl')
              containers.push(...(child.children.slice(1) as OoxmlElement[]));
        const container = containers[next(containers.length)]!;
        const from = next(container.children.length + 1);
        const to = Math.min(container.children.length, from + next(3));
        const fresh = bodyOf(part(Array.from({ length: next(3) }, () => block(2)).join('')));
        const children = [
          ...container.children.slice(0, from),
          ...fresh.children.map(renamed),
          ...container.children.slice(to),
        ];
        const edited = replaceChildren(source, container.id, children, { deferValidation: true });
        if (!edited.ok) throw new Error('refused');
        source = edited.part;
        // One transaction can change two places before anybody reads the list.
        if (next(3) === 0) continue;
        const blocks = storyBlocks(source);
        if (storyBlockChange(blocks)?.previous.deref() === read) carriedLists += 1;
        read = blocks;
        enumerateDocumentSectionsBounded(source);
        versions.push(source);
      }
      for (const version of versions) {
        const carried = storyBlocks(version);
        const fresh = storyBlocks(cold(version));
        expect(ids(carried)).toEqual(ids(fresh));
        expect(ids(numberingFlowBlocks(carried))).toEqual(ids(numberingFlowBlocks(fresh)));
        expect(enumerateDocumentSectionsBounded(version)).toEqual(
          enumerateDocumentSectionsBounded(cold(version))
        );
      }
    }
    expect(carriedLists).toBeGreaterThan(100);
  });
});

describe('the paragraphs that hold an ordinary move range', () => {
  const stamp = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
  test('a range inside a paragraph names that paragraph', () => {
    const root = part(
      `<w:p><w:moveFromRangeStart w:id="1" w:name="m" ${stamp}/><w:moveFrom w:id="2" ${stamp}><w:r><w:t>moved</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>` +
        plain('elsewhere')
    ).root;
    const found = paragraphsWithOrdinaryMoves(root);
    expect(found).not.toBe('everywhere');
    expect(found === 'everywhere' ? 0 : found.size).toBeLessThanOrEqual(1);
  });

  test('a range between blocks reaches every card', () => {
    const root = part(
      `<w:moveFromRangeStart w:id="1" w:name="m" ${stamp}/>` +
        `<w:p><w:del w:id="2" ${stamp}><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>` +
        `<w:moveFromRangeEnd w:id="1"/>` +
        plain('elsewhere')
    ).root;
    expect(paragraphsWithOrdinaryMoves(root)).toBe('everywhere');
  });
});

describe('story blocks after a table edit', () => {
  const table =
    '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
    '<w:tr><w:tc>' +
    plain('cell') +
    '</w:tc></w:tr></w:tbl>';

  test('does not revisit unrelated paragraphs when a visible table changes', () => {
    const source = part(plain('before') + hiddenNumbered + table + plain('after'));
    const watched = watchFirstBlock(source);
    const before = watched.part;
    const first = storyBlocks(before);
    const tableBlock = first.find((block) => block.kind === 'table')!;
    const findParagraph = (node: OoxmlNode): OoxmlNode | undefined =>
      node.kind === 'paragraph'
        ? node
        : node.kind === 'textValue'
          ? undefined
          : node.children.map(findParagraph).find(Boolean);
    const edited = applyTreeOp(before, {
      op: 'insertText',
      paragraphId: findParagraph(tableBlock)!.id,
      offset: 2,
      text: 'x',
    });
    if (!edited.ok) throw Error(edited.reason);
    const reads = watched.reads();
    const carried = storyBlocks(edited.part);
    expect(watched.reads()).toBe(reads);
    const fresh = storyBlocks(cold(edited.part));
    expect(carried).toEqual(fresh);
    expect(numberingFlowBlocks(carried)).toEqual(numberingFlowBlocks(fresh));
    expect(carried[0]).toBe(first[0]);
  });
});

test('an answer per block is asked again only for the blocks that an edit changed', () => {
  let source = part(Array.from({ length: 300 }, (_, at) => plain(`text ${at}`)).join(''));
  let asked = 0;
  const isShort = (block: OoxmlNode): boolean => {
    asked += 1;
    return block.kind === 'paragraph' && block.children.length < 2;
  };
  const finder = new ChildFinder(isShort);
  finder.in(storyBlocks(source));
  expect(asked).toBe(300);
  for (let step = 0; step < 40; step += 1) {
    const body = source.root.children[0] as OoxmlElement;
    const at = (step * 37) % (body.children.length - 2);
    const [first, second] = [body.children[at]!, body.children[at + 1]!];
    const op =
      step % 3 === 0
        ? ({ op: 'splitParagraph', paragraphId: first.id, offset: 2 } as const)
        : step % 3 === 1
          ? ({ op: 'joinParagraphs', firstId: first.id, secondId: second.id } as const)
          : ({ op: 'insertText', paragraphId: first.id, offset: 0, text: 'x' } as const);
    const result = applyTreeOp(source, op);
    if (!result.ok) throw new Error(result.reason);
    source = result.part;
    const blocks = storyBlocks(source);
    asked = 0;
    const places = finder.in(blocks);
    expect(asked).toBeLessThan(4);
    expect(places).toEqual(blocks.flatMap((block, place) => (isShort(block) ? [place] : [])));
  }
});
