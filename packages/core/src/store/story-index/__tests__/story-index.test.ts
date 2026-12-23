// The story index against plain walks of the same tree: on every fixture document, and after
// random edits, where an advanced index must equal one that is made from nothing.

import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  bodyStoryRoot,
  readOoxmlPackage,
  readOoxmlPart,
  storyParagraphs,
  storyRootsOf,
  TreeDocumentStore,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPackage,
  type OoxmlParagraphNode,
  type OoxmlPart,
} from '../../index.ts';
import { singlePartPackage } from '../../package/ooxml-package.ts';
import { paragraphLength } from '../../store/tree-op-segments.ts';
import {
  effectOf,
  listEffects,
  listItem,
  writtenListSlots,
  type ListEffects,
  type ListItem,
} from '../list-state.ts';
import {
  joinFacts,
  NO_FACTS,
  type ParagraphRole,
  type ParagraphRoles,
  type StoryFacts,
} from '../story-facts.ts';
import { StoryIndexer, type StoryIndex } from '../story-index.ts';
import { factsBefore, findPlace, selectBlocks, StoryLocator } from '../story-places.ts';

const FIXTURES = resolve(import.meta.dir, '../../../../../../e2e/fixtures');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const child = (node: OoxmlNode | undefined, name: string): OoxmlElement | undefined =>
  node && node.kind !== 'textValue'
    ? (node.children.find((c) => c.kind !== 'textValue' && c.localName === name) as
        OoxmlElement | undefined)
    : undefined;
const value = (node: OoxmlElement | undefined): string | undefined =>
  node?.attributes.find((attribute) => attribute.localName === 'val')?.value;

let read = 0;
const items = new Map<string, ListItem>();
/** An item of a list whose levels all start at 1 and restart after any level above. */
function itemOf(list: number, level: number): ListItem {
  const key = `${list} ${level}`;
  let known = items.get(key);
  if (!known) {
    known = listItem({
      list,
      level,
      starts: new Array<number>(9).fill(1),
      restartsDeeper: () => true,
      restarts: null,
    });
    items.set(key, known);
  }
  return known;
}

/** What the paragraph alone says. */
const roleOf = (paragraph: OoxmlParagraphNode): ParagraphRole => {
  read += 1;
  const properties = child(paragraph, 'pPr');
  const numbering = child(properties, 'numPr');
  const id = value(child(numbering, 'numId'));
  return {
    uses: [],
    list: id ? itemOf(Math.abs(Number(id)), Number(value(child(numbering, 'ilvl')) ?? 0)) : null,
    heading: /^heading/i.test(value(child(properties, 'pStyle')) ?? ''),
    startsPage: child(properties, 'pageBreakBefore') !== undefined,
    keepsNext: child(properties, 'keepNext') !== undefined,
    hidden: child(child(properties, 'rPr'), 'vanish') !== undefined,
    frame: child(properties, 'framePr') !== undefined,
  };
};
const ROLES: ParagraphRoles = {
  of: roleOf,
  changedSince: () => null,
  continuedCells: () => new Set(),
};

/** Facts as plain data, with the lists by number. */
const plain = (facts: StoryFacts) => ({
  ...facts,
  lists: [...listEffects(facts.lists)],
  listRestarts: null,
  uses: null,
});
const flat = (index: StoryIndex): unknown[] =>
  index.blocks
    .toArray()
    .map((block) => [
      block.node.id,
      plain(block.facts),
      plain(block.own),
      block.content && flat(block.content),
    ]);

/** The number of an item, counted one after the other. */
function numbers(paragraphs: readonly OoxmlNode[]): (number | null)[] {
  const lists = new Map<number, number[]>();
  return paragraphs.map((paragraph) => {
    const item = roleOf(paragraph as OoxmlParagraphNode).list;
    if (!item) return null;
    const levels = lists.get(item.list) ?? new Array<number>(9).fill(0);
    lists.set(item.list, levels);
    for (let above = 0; above < item.level; above += 1) levels[above] ||= 1;
    levels[item.level]! += 1;
    levels.fill(0, item.level + 1);
    return levels[item.level]!;
  });
}
const counted = (lists: ListEffects, { list, level }: ListItem) =>
  effectOf(lists, list)?.[level]?.value;

function checkStory(part: OoxmlPart, root: OoxmlElement, index: StoryIndex): void {
  const paragraphs = storyParagraphs(root) as readonly OoxmlParagraphNode[];
  expect(index.blocks.size).toBe(root.children.length);
  expect(index.blocks.summary.paragraphs).toBe(paragraphs.length);
  const expected = numbers(paragraphs);
  const locator = new StoryLocator();
  let text = 0;
  const step = Math.max(1, Math.floor(paragraphs.length / 40));
  paragraphs.forEach((paragraph, at) => {
    if (at % step === 0) {
      const place = locator.placeOf(part, index, paragraph.id)!;
      expect(place.block.node).toBe(paragraph);
      const before = factsBefore(place);
      expect([before.paragraphs, before.text]).toEqual([at, text]);
      const item = roleOf(paragraph).list;
      const through = joinFacts(before, place.block.facts).lists;
      if (item) expect(counted(through, item)).toBe(expected[at]!);
      const found = findPlace(index, (facts) => facts.paragraphs > at)!;
      expect(found.block.node).toBe(paragraph);
      expect(found.path.map((point) => point.at)).toEqual(place.path.map((point) => point.at));
    }
    text += paragraphLength(paragraph);
  });
  expect(index.blocks.summary.text).toBe(text);
  expect(findPlace(index, (facts) => facts.paragraphs > paragraphs.length)).toBeNull();
}

describe('on the fixture documents', () => {
  for (const name of readdirSync(FIXTURES, { recursive: true }) as string[]) {
    if (!name.endsWith('.docx')) continue;
    const loaded = readOoxmlPackage(new Uint8Array(readFileSync(resolve(FIXTURES, name))));
    if (!loaded.ok) continue;
    test(name, () => {
      const indexer = new StoryIndexer(ROLES);
      for (const part of loaded.package.parts.values())
        for (const { root } of storyRootsOf(part))
          checkStory(part, root as OoxmlElement, indexer.of(root as OoxmlElement));
    });
  }
});

const bodyOf = (part: OoxmlPart) => bodyStoryRoot(part) as OoxmlElement;

function open(body: string): OoxmlPackage {
  const loaded = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!loaded.ok) throw new Error(loaded.reason);
  return singlePartPackage(loaded.part);
}
const p = (text: string, properties = '') =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const item = (text: string, level: number, list = 1) =>
  p(text, `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${list}"/></w:numPr>`);
const table = (rows: string[][]) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${rows
    .map((row) => `<w:tr>${row.map((cell) => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`)
    .join('')}</w:tbl>`;
const control = (body: string) => `<w:sdt><w:sdtPr/><w:sdtContent>${body}</w:sdtContent></w:sdt>`;

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

describe('after edits', () => {
  test('an advanced index equals a new one, and undo returns the old one', () => {
    const next = random(17);
    const blocks = Array.from({ length: 90 }, (_, at) =>
      at % 9 === 4
        ? table([
            [p(`a${at}`), item(`b${at}`, 1) + p('')],
            [p('c'), control(p(`d${at}`) + p('e'))],
          ])
        : at % 9 === 7
          ? control(item(`f${at}`, 0, 2) + table([[p('g')]]) + p('h'))
          : at % 3 === 0
            ? item(`i${at}`, at % 4, 1 + (at % 2))
            : p(`text ${at}`)
    );
    const pkg = open(blocks.join('') + p('last'));
    const store = new TreeDocumentStore(pkg, pkg.mainDocumentPart);
    const indexer = new StoryIndexer(ROLES);
    let index = indexer.of(bodyOf(store.part));
    const undone: StoryIndex[] = [];
    const seen = new Set<string>();
    for (let step = 0; step < 300; step += 1) {
      const paragraphs = storyParagraphs(bodyOf(store.part)) as readonly OoxmlParagraphNode[];
      const at = paragraphs[next(paragraphs.length)]!;
      const length = paragraphLength(at);
      const before = store.part;
      const kind = next(6);
      const result = store.transact((ctx) => {
        if (kind < 2)
          ctx.apply({ op: 'insertText', paragraphId: at.id, offset: next(length + 1), text: 'xy' });
        else if (kind === 2)
          ctx.apply({ op: 'splitParagraph', paragraphId: at.id, offset: next(length + 1) });
        else if (kind === 3) ctx.apply({ op: 'deleteBlock', blockId: at.id });
        else if (kind === 4 && length > 0)
          ctx.apply({ op: 'deleteText', paragraphId: at.id, start: 0, end: 1 + next(length) });
        else {
          // Two places in one transaction.
          ctx.apply({ op: 'insertText', paragraphId: paragraphs[0]!.id, offset: 0, text: 'q' });
          ctx.apply({ op: 'insertText', paragraphId: at.id, offset: 0, text: 'z' });
        }
      });
      if (!result.ok || store.part === before) continue;
      seen.add(String(kind));
      undone.push(index);
      index = indexer.of(bodyOf(store.part), index);
      expect(flat(index)).toEqual(flat(new StoryIndexer(ROLES).of(bodyOf(store.part))));
      if (step % 20 === 0) checkStory(store.part, bodyOf(store.part), index);
    }
    expect(seen.size).toBe(6);
    // The store keeps a bounded number of undo steps.
    while (store.canUndo) {
      store.undo();
      expect(indexer.of(bodyOf(store.part), index)).toBe(undone.pop()!);
    }
  });

  test('one key reads one paragraph, whatever the length of the story', () => {
    const cost = (length: number): number => {
      const pkg = open(Array.from({ length }, (_, at) => p(`text ${at}`)).join(''));
      const store = new TreeDocumentStore(pkg, pkg.mainDocumentPart);
      const indexer = new StoryIndexer(ROLES);
      let index = indexer.of(bodyOf(store.part));
      const id = index.blocks.get(length >> 1)!.node.id;
      read = 0;
      for (let key = 0; key < 20; key += 1) {
        store.transact((ctx) => {
          ctx.apply({ op: 'insertText', paragraphId: id, offset: 0, text: 'x' });
        });
        index = indexer.of(bodyOf(store.part), index);
      }
      return read;
    };
    expect(cost(200)).toBe(20);
    expect(cost(4000)).toBe(20);
  });
});

const field = (instruction: string[]) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r>${instruction
    .map((text) => `<w:r><w:instrText>${text}</w:instrText></w:r>`)
    .join('')}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>` +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

test('counts what a block holds, and selects only blocks that hold a fact', () => {
  const pkg = open(
    p('a', '<w:pageBreakBefore/><w:keepNext/>') +
      control(p('b') + table([[p('c', '<w:sectPr/>')]])) +
      `<w:p>${field([' PA', 'GE '])}${field(['TOC \\o'])}<w:fldSimple w:instr=" SEQ Figure "/></w:p>` +
      '<w:bookmarkStart w:id="1" w:name="n"/><w:bookmarkEnd w:id="1"/>' +
      '<w:p><w:r><w:br w:type="page"/><w:t>x</w:t><w:br/></w:r></w:p>' +
      `<w:p>${field(['PAGEREF x'])}<w:ins w:id="2" w:author="A"><w:r><w:t>y</w:t></w:r></w:ins></w:p>` +
      '<w:p><w:pPr><w:pPrChange w:id="3" w:author="A"><w:pPr><w:sectPr/></w:pPr></w:pPrChange></w:pPr></w:p>'
  );
  const index = new StoryIndexer(ROLES).of(bodyOf(pkg.parts.get(pkg.mainDocumentPart)!));
  expect(plain(index.blocks.summary)).toEqual({
    ...plain(NO_FACTS),
    paragraphs: 7,
    text: index.blocks.summary.text,
    sections: 2,
    pageBreaks: 2,
    keepsNext: 1,
    fields: 4,
    contentsFields: 1,
    pageFields: 2,
    sequenceFields: 1,
    bookmarks: 1,
    controls: 1,
    tables: 1,
    revisions: 2,
  });
  const names = (holds: (facts: StoryFacts) => boolean) =>
    [...selectBlocks(index, holds)].map((block) => (block.node as OoxmlElement).localName);
  expect(names((facts) => facts.sections > 0)).toEqual(['p', 'sectPr']);
  expect(names((facts) => facts.bookmarks > 0)).toEqual(['bookmarkStart']);
  expect(names((facts) => facts.controls > 0)).toEqual(['sdt']);
  expect(names((facts) => facts.tables > 0)).toEqual(['tbl']);
  expect(names((facts) => facts.footnotes > 0)).toEqual([]);
});

describe('with 2,000 different lists', () => {
  const LISTS = 2000;
  const pkg = open(
    Array.from({ length: LISTS * 2 }, (_, at) => item(`t${at}`, at % 3, 1 + (at % LISTS))).join('')
  );
  const store = () => new TreeDocumentStore(pkg, pkg.mainDocumentPart);

  test('one more list item does not join every list again', () => {
    const live = store();
    const indexer = new StoryIndexer(ROLES);
    let index = indexer.of(bodyOf(live.part));
    let slots = 0;
    const steps = 20;
    const next = random(3);
    for (let step = 0; step < steps; step += 1) {
      const at = index.blocks.get(next(index.blocks.size - 1))!.node.id;
      expect(
        live.transact((ctx) => {
          ctx.apply({ op: 'splitParagraph', paragraphId: at, offset: 1 });
        }).ok
      ).toBe(true);
      const before = writtenListSlots();
      index = indexer.of(bodyOf(live.part), index);
      slots += writtenListSlots() - before;
    }
    checkStory(live.part, bodyOf(live.part), index);
    // At most three nodes of 32 slots for each of the joins on the way up.
    expect(slots / steps).toBeLessThan(LISTS / 2);
  });

  test('typing in a list item copies no list map', () => {
    const live = store();
    const indexer = new StoryIndexer(ROLES);
    let index = indexer.of(bodyOf(live.part));
    const id = index.blocks.get(LISTS)!.node.id;
    const key = (): void => {
      live.transact((ctx) => {
        ctx.apply({ op: 'insertText', paragraphId: id, offset: 0, text: 'x' });
      });
      index = indexer.of(bodyOf(live.part), index);
    };
    const before = writtenListSlots();
    key();
    expect(writtenListSlots() - before).toBe(0);
  });
});
