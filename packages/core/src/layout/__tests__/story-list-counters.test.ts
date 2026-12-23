// The list counters of the story index against the walk that counts one paragraph after the other,
// for random numberings, tables with merged cells, and random edits.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  bodyStoryRoot,
  readOoxmlPackage,
  readOoxmlPart,
  storyParagraphs,
  type OoxmlElement,
  type OoxmlPackage,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { withPart } from '../../store/package/ooxml-package.ts';
import { replaceChildren } from '../../store/package/ooxml-edit.ts';
import { DocumentChanges } from '../../store/story-index/document-changes.ts';
import { restartedNums, writtenListSlots } from '../../store/story-index/list-state.ts';
import { StoryLocator } from '../../store/story-index/story-places.ts';
import { createListCounterState, saveListCounters } from '../list-counters.ts';
import { paragraphListPrelude } from '../list-paragraph-prelude.ts';
import { resolveStoryListItems, withNumberingStyleLinks } from '../list-resolve.ts';
import { StoryListItems } from '../story-list-items.ts';
import { storyBlocks } from '../story-roots.ts';
import { buildNumberingIndex } from '../numbering-index.ts';
import { createParagraphRoles } from '../paragraph-roles.ts';
import { buildStyleCascadeTable } from '../style-cascade.ts';
import { walkStoryParagraphs } from '../story-paragraph-walk.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const EMPTY = resolve(import.meta.dir, '../../../../../e2e/fixtures/empty.docx');
const DOCUMENT = '/word/document.xml';
const NUMBERING = '/word/numbering.xml';

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}
type Random = ReturnType<typeof random>;

function partOf(xml: string, name: string): OoxmlPart {
  const read = readOoxmlPart(xml, { name, contentType: 'application/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const numberingPart = (content: string) =>
  partOf(`<w:numbering xmlns:w="${W}">${content}</w:numbering>`, NUMBERING);
const abstract = (id: number, levels: readonly { start: number; restart?: number }[]) =>
  `<w:abstractNum w:abstractNumId="${id}">${levels
    .map(
      ({ start, restart }, at) =>
        `<w:lvl w:ilvl="${at}"><w:start w:val="${start}"/><w:numFmt w:val="decimal"/>` +
        `${restart === undefined ? '' : `<w:lvlRestart w:val="${restart}"/>`}<w:lvlText w:val="%${at + 1}."/></w:lvl>`
    )
    .join('')}</w:abstractNum>`;
const num = (id: number, of: number, starts: readonly (readonly [number, number])[] = []) =>
  `<w:num w:numId="${id}"><w:abstractNumId w:val="${of}"/>${starts
    .map(
      ([level, start]) =>
        `<w:lvlOverride w:ilvl="${level}"><w:startOverride w:val="${start}"/></w:lvlOverride>`
    )
    .join('')}</w:num>`;

/** Three abstract lists, and twelve `w:num` that share them. */
function randomNumbering(next: Random): OoxmlPart {
  const lists = [0, 1, 2].map((id) =>
    abstract(
      id,
      Array.from({ length: 6 + next(4) }, (_, at) => ({
        start: next(4),
        ...(next(3) === 0 ? { restart: next(at + 2) } : {}),
      }))
    )
  );
  const nums = Array.from({ length: 12 }, (_, id) =>
    num(
      id + 1,
      next(3),
      next(2) === 0
        ? []
        : Array.from({ length: 1 + next(3) }, () => [next(4), 1 + next(9)] as const)
    )
  );
  return numberingPart(lists.join('') + nums.join(''));
}

let written = 0;
const item = (numId: number, level: number) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr><w:r><w:t>i${(written += 1)}</w:t></w:r></w:p>`;
const plain = () => `<w:p><w:r><w:t>p${(written += 1)}</w:t></w:r></w:p>`;
const paragraph = (next: Random) =>
  // One `w:num` in fourteen does not exist.
  next(4) === 0 ? plain() : item(1 + next(13), next(3) === 0 ? next(9) : next(3));
function table(next: Random, depth = 0): string {
  const cell = (continues: boolean) =>
    `<w:tc><w:tcPr>${continues ? '<w:vMerge/>' : next(2) ? '<w:vMerge w:val="restart"/>' : ''}</w:tcPr>${
      depth < 2 && next(6) === 0 ? table(next, depth + 1) : ''
    }${paragraph(next)}${next(2) ? paragraph(next) : ''}</w:tc>`;
  return `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${Array.from(
    { length: 1 + next(4) },
    // A bookmark can stand between two rows.
    () =>
      `<w:tr>${cell(next(3) === 0)}${cell(next(3) === 0)}</w:tr>${
        next(3) === 0 ? `<w:bookmarkEnd w:id="${(written += 1)}"/>` : ''
      }`
  ).join('')}</w:tbl>`;
}
const control = (next: Random) =>
  `<w:sdt><w:sdtPr/><w:sdtContent>${paragraph(next)}${paragraph(next)}</w:sdtContent></w:sdt>`;
const block = (next: Random) =>
  next(12) === 0 ? table(next) : next(15) === 0 ? control(next) : paragraph(next);

function open(body: string, numbering: OoxmlPart): OoxmlPackage {
  const loaded = readOoxmlPackage(new Uint8Array(readFileSync(EMPTY)));
  if (!loaded.ok) throw new Error(loaded.reason);
  const document = `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
  return withPart(withPart(loaded.package, partOf(document, DOCUMENT)), numbering);
}
const bodyOf = (pkg: OoxmlPackage) => bodyStoryRoot(pkg.parts.get(DOCUMENT)!) as OoxmlElement;

/** What each paragraph counts, by the walk of the whole story. */
function walked(pkg: OoxmlPackage): Map<string, (number | null)[]> {
  const cascade = buildStyleCascadeTable(null);
  const index = withNumberingStyleLinks(
    buildNumberingIndex(pkg.parts.get(NUMBERING)!.root),
    cascade
  );
  const state = createListCounterState(index);
  const counts = new Map<string, (number | null)[]>();
  const flat = (nodes: readonly OoxmlElement[]): OoxmlElement[] =>
    nodes.flatMap((node) =>
      node.kind === 'contentControl'
        ? flat(
            (node.children as OoxmlElement[]).find(({ kind }) => kind === 'contentControlContent')!
              .children as OoxmlElement[]
          )
        : [node]
    );
  const blocks = flat(bodyOf(pkg).children as OoxmlElement[]);
  for (const node of walkStoryParagraphs(blocks, 8, true)) {
    const { numPr } = paragraphListPrelude(node, cascade);
    const advanced = numPr && state.advance(numPr.numId, numPr.ilvl);
    if (!advanced) continue;
    const { counters, initialized } = saveListCounters(state);
    const counting = initialized.get(advanced.abstractNumId)!;
    counts.set(
      node.id,
      counters.get(advanced.abstractNumId)!.map((value, level) => (counting[level] ? value : null))
    );
  }
  return counts;
}

/** The counters of every paragraph, or of those that `ids` names, by the index. */
function indexed(changes: DocumentChanges, pkg: OoxmlPackage) {
  const locator = new StoryLocator();
  const root = bodyOf(pkg);
  const counts = new Map<string, (number | null)[]>();
  for (const { id } of storyParagraphs(root)) {
    const place = locator.placeOf(pkg.parts.get(DOCUMENT)!, changes.story(root), id)!;
    const counted = changes.listCounters(root, place);
    if (counted) counts.set(id, [...counted.counters]);
  }
  return counts;
}

const record = (changes: DocumentChanges, pkg: OoxmlPackage) =>
  changes.record(pkg, { fromRevision: 0, toRevision: 1, origin: '' });
const idsOf = (pkg: OoxmlPackage) => bodyOf(pkg).children.map(({ id }) => id);

/** `pkg` with other children in a node of the body. */
function withChildren(pkg: OoxmlPackage, id: string, children: OoxmlElement['children']) {
  const result = replaceChildren(pkg.parts.get(DOCUMENT)!, id, children, { deferValidation: true });
  if (!result.ok) throw new Error('refused');
  return withPart(pkg, result.part);
}

describe('random numberings and edits', () => {
  let named = 0;
  /** New nodes for the document, with ids of their own. */
  const fresh = (xml: string): OoxmlElement[] =>
    bodyOf(open(xml, numberingPart('')))
      .children.slice(0, -1)
      .map(function renamed(node): never {
        const id = `${DOCUMENT}#test:${(named += 1)}`;
        return (
          node.kind === 'textValue'
            ? { ...node, id }
            : { ...node, id, children: node.children.map(renamed) }
        ) as never;
      });

  for (const seed of [1, 2, 3, 4, 5, 6])
    test(`seed ${seed}`, () => {
      const next = random(seed);
      let pkg = open(Array.from({ length: 90 }, () => block(next)).join(''), randomNumbering(next));
      const changes = new DocumentChanges(pkg, createParagraphRoles());
      expect(indexed(changes, pkg)).toEqual(walked(pkg));
      // The document has what this test is about.
      const { summary } = changes.story(bodyOf(pkg)).blocks;
      expect(walked(pkg).size).toBeGreaterThan(40);
      expect([...restartedNums(summary.listRestarts)].length).toBeGreaterThan(1);
      const history = [pkg];
      // What a reader keeps that takes the later numbers a few at a time.
      const kept = new Map(walked(pkg));
      changes.renumbered(bodyOf(pkg));
      for (let step = 0; step < 40; step += 1) {
        const body = bodyOf(pkg);
        const at = next(body.children.length - 1);
        const children = body.children.slice();
        const tables = body.children.filter(({ kind }) => kind === 'table') as OoxmlElement[];
        switch (next(8)) {
          case 0:
            pkg = history[next(history.length)]!;
            break;
          case 1:
            pkg = withPart(pkg, randomNumbering(next));
            break;
          case 2: {
            // Rows change places, so a cell continues another merge than before.
            const rows = tables[next(tables.length)];
            if (!rows) continue;
            const inside = rows.children.slice();
            const first = inside.findIndex(({ kind }) => kind === 'tableRow');
            const [moved] = inside.splice(first + next(inside.length - first), 1);
            inside.splice(first + next(inside.length - first + 1), 0, moved!);
            pkg = withChildren(pkg, rows.id, inside);
            break;
          }
          case 3:
            children.splice(at, 1 + next(4));
            pkg = withChildren(pkg, body.id, [...children.slice(0, -1), body.children.at(-1)!]);
            break;
          case 4: {
            const [taken] = children.splice(at, 1);
            children.splice(next(children.length - 1), 0, taken!);
            pkg = withChildren(pkg, body.id, children);
            break;
          }
          default:
            children.splice(at, next(2), ...fresh(block(next)));
            pkg = withChildren(pkg, body.id, children);
        }
        record(changes, pkg);
        const counted = walked(pkg);
        expect(indexed(changes, pkg)).toEqual(counted);
        const later = changes.renumbered(bodyOf(pkg));
        for (let left = next(3) === 0 ? next(12) : Infinity; left > 0; left -= 1) {
          const told = later.next();
          if (!told) break;
          kept.set(told.place.block.node.id, [...told.counters]);
        }
        if (later.finished) {
          for (const [id, counters] of counted) {
            // It reads the number of a paragraph that it has not seen when it comes to it.
            if (!kept.has(id)) kept.set(id, counters);
            expect(kept.get(id)).toEqual(counters);
          }
          for (const id of kept.keys()) if (!counted.has(id)) kept.delete(id);
        }
        history.push(pkg);
      }
    });
});

test('later items are told until the list is again what it was', () => {
  const numbering = numberingPart(abstract(0, [{ start: 1 }, { start: 1 }]) + num(1, 0));
  const section = item(1, 0) + item(1, 1).repeat(1) + item(1, 1) + item(1, 1);
  const pkg = open(plain() + section + section + section.repeat(300), numbering);
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  const root = bodyOf(pkg);
  const later = changes.renumbered(root);
  expect(later.next()).toBeNull();
  const insert = (at: number, xml: string, of: OoxmlPackage) => {
    const added = JSON.parse(
      JSON.stringify(bodyOf(open(xml, numbering)).children[0]).replaceAll('"id":"', '"id":"new-')
    ) as OoxmlElement;
    const next = withChildren(of, root.id, bodyOf(of).children.toSpliced(at, 0, added));
    record(changes, next);
    return next;
  };
  const told = () => {
    const ids: string[] = [];
    for (let next = changes.renumbered(root).next(); next; next = changes.renumbered(root).next())
      ids.push(next.place.block.node.id);
    return ids;
  };
  insert(3, plain(), pkg);
  expect(told()).toEqual([]);
  // One more item on level 1: itself, and the two after it. The next item of level 0 ends it.
  const longer = insert(3, item(1, 1), pkg);
  expect(told()).toEqual(idsOf(longer).slice(3, 6));
  // One more on level 0 moves every later item of level 0 and nothing between them stops it.
  const more = insert(1, item(1, 0), longer);
  expect(told().length).toBe(bodyOf(more).children.length - 2);
});

test('an item read alone is the item of the walk', () => {
  const items = new StoryListItems({
    storyIndex: (root) => changes.story(root),
    listCounters: (root, place) => changes.listCounters(root, place),
    renumbered: (root) => changes.renumbered(root),
  });
  const next = random(17);
  const pkg = open(Array.from({ length: 200 }, () => block(next)).join(''), randomNumbering(next));
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  const root = bodyOf(pkg);
  const part = pkg.parts.get(DOCUMENT)!;
  const styles = buildStyleCascadeTable(null);
  const look = {
    numbering: buildNumberingIndex(pkg.parts.get(NUMBERING)!.root),
    styles,
    isFontAvailable: undefined,
  };
  const all = resolveStoryListItems(storyBlocks(part), look.numbering, styles);
  expect(all.size).toBeGreaterThan(80);
  const read = new Map(
    storyParagraphs(root).flatMap(({ id }) => {
      const item = items.get(part, root, id, look);
      return item ? [[id, item] as const] : [];
    })
  );
  expect(read).toEqual(new Map(all));
  for (const [id, item] of read) expect(items.get(part, root, id, look)).toBe(item);
});

test('a story with LISTNUM fields counts in a walk, through the same reader', () => {
  const field = (instruction: string) =>
    `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
  const numbering = numberingPart(abstract(0, [{ start: 1 }, { start: 1 }]) + num(1, 0));
  const pkg = open(
    plain() + item(1, 0) + field('LISTNUM \\l 1') + item(1, 0) + item(1, 0),
    numbering
  );
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  const items = new StoryListItems({
    storyIndex: (root) => changes.story(root),
    listCounters: (root, place) => changes.listCounters(root, place),
    renumbered: (root) => changes.renumbered(root),
  });
  const look = {
    numbering: buildNumberingIndex(pkg.parts.get(NUMBERING)!.root),
    styles: buildStyleCascadeTable(null),
    isFontAvailable: undefined,
  };
  const markers = (of: OoxmlPackage) =>
    storyParagraphs(bodyOf(of)).map(
      ({ id }) => items.get(of.parts.get(DOCUMENT)!, bodyOf(of), id, look)?.markerText
    );
  // The field counts on the list of the item before it.
  expect(markers(pkg)).toEqual([undefined, '1.', undefined, '3.', '4.']);
  const [first, one, listNum, ...rest] = bodyOf(pkg).children;
  const typed = JSON.parse(JSON.stringify(first).replace(/p\d+/, 'typed')) as OoxmlElement;
  const plainEdit = withChildren(pkg, bodyOf(pkg).id, [typed, one!, listNum!, ...rest]);
  record(changes, plainEdit);
  const walk = (of: OoxmlPackage) => items.walked(of.parts.get(DOCUMENT)!, bodyOf(of), look);
  const before = walk(pkg);
  expect(walk(plainEdit)).toBe(before);
  const shorter = withChildren(plainEdit, bodyOf(pkg).id, [typed, listNum!, ...rest]);
  record(changes, shorter);
  // Without an item before it the field counts on a list of its own.
  expect(markers(shorter)).toEqual([undefined, undefined, '1.', '2.']);
  const told: (string | undefined)[] = [];
  for (;;) {
    const next = items.nextMoved(shorter.parts.get(DOCUMENT)!, bodyOf(shorter), look);
    if (!next) break;
    told.push(next.item?.markerText);
  }
  expect(told).toEqual(['1.', '2.', undefined]);
});

test('a later item changes when the item that spent a restart goes', () => {
  const numbering = numberingPart(
    abstract(0, [{ start: 1 }]) + num(1, 0, [[0, 1]]) + num(2, 0, [[0, 1]])
  );
  const pkg = open(item(1, 0) + item(2, 0) + item(1, 0), numbering);
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  const first = (of: OoxmlPackage) => [...indexed(changes, of).values()].map(([level]) => level);
  expect(first(pkg)).toEqual([1, 1, 2]);
  const without = withChildren(pkg, bodyOf(pkg).id, bodyOf(pkg).children.slice(1));
  const { stories } = record(changes, without);
  expect(first(without)).toEqual([1, 1]);
  expect([...stories[0]!.facts]).toContain('lists');
});

test('a row past a bookmark follows a change of the row above it', () => {
  const row = (merge: string) => `<w:tr><w:tc><w:tcPr>${merge}</w:tcPr>${item(1, 0)}</w:tc></w:tr>`;
  const table = (first: string) =>
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${row(first)}<w:bookmarkEnd w:id="1"/>${row('<w:vMerge/>')}</w:tbl>`;
  const numbering = numberingPart(abstract(0, [{ start: 1 }]) + num(1, 0));
  const pkg = open(table('<w:vMerge w:val="restart"/>'), numbering);
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  expect(indexed(changes, pkg).size).toBe(1);
  const rows = bodyOf(pkg).children[0] as OoxmlElement;
  const other = bodyOf(open(table(''), numbering)).children[0] as OoxmlElement;
  const at = rows.children.findIndex(({ kind }) => kind === 'tableRow');
  const alone = JSON.parse(
    JSON.stringify(other.children[at]).replaceAll('"id":"', '"id":"other-')
  ) as OoxmlElement;
  const next = withChildren(pkg, rows.id, rows.children.with(at, alone));
  record(changes, next);
  expect(walked(next).size).toBe(2);
  expect(indexed(changes, next)).toEqual(walked(next));
});

test('a key in a table of 2,000 rows joins the way down to its cell', () => {
  const numbering = numberingPart(
    abstract(0, [{ start: 1 }]) + Array.from({ length: 40 }, (_, at) => num(at + 1, 0)).join('')
  );
  const rows = Array.from(
    { length: 2000 },
    (_, at) => `<w:tr><w:tc>${item(1 + (at % 40), 0)}</w:tc></w:tr>`
  );
  const pkg = open(
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${rows.join('')}</w:tbl>`,
    numbering
  );
  const changes = new DocumentChanges(pkg, createParagraphRoles());
  changes.story(bodyOf(pkg));
  const cell = storyParagraphs(bodyOf(pkg))[1000]!;
  const next = withChildren(pkg, cell.id, cell.children.slice(0, 1));
  const before = writtenListSlots();
  record(changes, next);
  // The table has 2,000 rows, each with an item of the list.
  expect(writtenListSlots() - before).toBeLessThan(200);
});

test('reading an item costs the same after 10 and after 1,000 restarts', () => {
  const cost = (restarts: number): number => {
    const nums = Array.from({ length: Math.min(restarts, 500) }, (_, at) =>
      num(at + 1, 0, [[1, 1]])
    );
    const numbering = numberingPart(abstract(0, [{ start: 1 }, { start: 1 }]) + nums.join(''));
    // Level 0 starts once and never again; level 1 starts again in every `w:num`.
    const items = Array.from({ length: 2000 }, (_, at) => item(1 + (at % nums.length), 1));
    const pkg = open(item(1, 0) + items.join(''), numbering);
    const changes = new DocumentChanges(pkg, createParagraphRoles());
    const root = bodyOf(pkg);
    const locator = new StoryLocator();
    const part = pkg.parts.get(DOCUMENT)!;
    const read = (id: string) =>
      changes.listCounters(root, locator.placeOf(part, changes.story(root), id)!);
    read(idsOf(pkg)[5]!);
    const before = writtenListSlots();
    read(idsOf(pkg)[1777]!);
    return writtenListSlots() - before;
  };
  const [few, many] = [cost(10), cost(500)];
  expect(many).toBeLessThanOrEqual(few * 2);
  expect(many).toBeLessThan(400);
});
