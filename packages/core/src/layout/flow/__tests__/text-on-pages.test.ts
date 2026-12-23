// Every text, picture and note of the document stands on the pages, once, after every edit.
//
// A part of a story can come back empty from the filler: a table that moves on, a row that waits for
// its note, a float that leaves with its anchor. It has to come again on a later page. Comparing
// with a layout from nothing does not find a part that both lose, so this compares with the store.

import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import {
  paragraphTextOf,
  TreeDocumentStore,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { layoutContext } from '../../__tests__/anchored-drawing-test-fixtures.ts';
import { createLayoutSession, layoutSemanticDocument, type SemanticLayout } from '../../index.ts';
import type { SemanticLayoutOptions } from '../../semantic-layout-options.ts';
import type { AnchoredDrawingRecord, InlineDrawingRecord } from '../../drawing-layout.ts';
import type { BlockFragmentRecord } from '../../semantic-records.ts';
import { story } from '../fill/__tests__/table-stories.ts';
import {
  columnDocument,
  randomStory as columnStory,
} from '../fill/columns/__tests__/column-stories.ts';
import { CELL_STORIES, cellStory } from '../fill/floats/__tests__/cell-stories.ts';
import {
  pictureDocument,
  randomStory as floatStory,
} from '../fill/floats/__tests__/float-stories.ts';
import {
  document as frameDocument,
  randomBody as frameBody,
} from '../fill/floats/__tests__/frame-stories.ts';
import {
  documentWithNotes,
  randomBody as tableBody,
} from '../fill/floats/__tests__/positioned-stories.ts';
import { document as noteDocument } from './document-stories.ts';
import { withGuides } from './guide-stories.ts';
import { changedFurniture, furnitureFault } from './shown-furniture.ts';
import { textboxDocument } from './textbox-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(1_200_000);

const STEPS = 14;

interface Made {
  readonly part: OoxmlPart;
  readonly options: SemanticLayoutOptions;
  /** An edit outside the body. */
  readonly change?: typeof changedFurniture;
}

const STORIES: readonly (readonly [string, number, (seed: number, mode: number) => Made])[] = [
  [
    'tables with merges, heights and keeps',
    24,
    (seed, mode) =>
      pictureDocument(
        story(seed, { merges: true, heights: true, keeps: true, nested: true, breaks: true }),
        mode
      ),
  ],
  [
    'pictures in cells',
    24,
    (seed, mode) => {
      const [, cells] = CELL_STORIES[(seed * 7) % CELL_STORIES.length]!;
      const body = cellStory(cells);
      const outside = seed % 2 === 0;
      return pictureDocument(
        outside ? body.replaceAll('layoutInCell="1"', 'layoutInCell="0"') : body,
        mode
      );
    },
  ],
  [
    'positioned tables with notes and pictures',
    24,
    (seed, mode) =>
      documentWithNotes(
        tableBody(seed, {
          from: 'both',
          tall: seed % 2 === 0,
          raised: seed % 3 === 0,
          pairs: true,
          tables: true,
          notes: true,
          pictures: seed % 4 === 0,
        }),
        seed,
        mode
      ),
  ],
  [
    'frames and drop caps beside tables',
    16,
    (seed, mode) =>
      frameDocument(
        frameBody(seed, { from: 'both', caps: true, tables: true, pictures: 'cells' }),
        mode
      ),
  ],
  [
    'frames as high as a page',
    24,
    (seed, mode) =>
      frameDocument(
        frameBody(seed, { from: 'both', caps: true, tables: true }).replace(
          /w:h="\d+" w:hRule="\w+"/g,
          'w:h="4900" w:hRule="exact"'
        ),
        mode
      ),
  ],
  [
    'pictures in the text',
    16,
    (seed, mode) => pictureDocument(floatStory(seed, ['after', 'back', 'fixed']), mode),
  ],
  [
    'sections with columns',
    16,
    (seed, mode) => columnDocument(columnStory(seed, { emptyMarks: seed % 2 === 0 }), mode),
  ],
  [
    'footnotes and endnotes in sections',
    24,
    (seed) => noteDocument(seed, { notes: true, sections: true, columns: seed % 2 === 0 }),
  ],
  [
    'notes that several references name',
    24,
    (seed) =>
      noteDocument(seed, {
        notes: true,
        repeats: true,
        sections: seed % 3 > 0,
        columns: seed % 2 === 0,
      }),
  ],
  [
    'headers and footers with numbers',
    32,
    (seed) => ({
      ...noteDocument(seed, {
        headers: true,
        sections: true,
        columns: seed % 3 === 0,
        notes: seed % 4 === 0,
      }),
      change: changedFurniture,
    }),
  ],
  ['text boxes', 32, textboxDocument],
  [
    'words with phonetic guides',
    20,
    (seed, mode) => {
      const body =
        seed % 2 === 0
          ? floatStory(seed, ['after', 'back', 'fixed'])
          : story(seed, { merges: true, keeps: true, nested: true });
      return pictureDocument(withGuides(body, seed), mode);
    },
  ],
];

const childrenOf = (node: OoxmlNode): readonly OoxmlNode[] =>
  node.kind === 'textValue' ? [] : node.children;
const named = (node: OoxmlNode, name: string): OoxmlElement | undefined =>
  childrenOf(node).find(
    (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === name
  );
const attribute = (node: OoxmlElement | undefined, name: string): string | undefined =>
  node?.attributes.find(({ localName }) => localName === name)?.value;

interface Site {
  readonly node: OoxmlElement;
  /** A header row stands again on later pages, with its pictures. */
  readonly repeats: boolean;
  readonly id: string;
  readonly parent: string;
  readonly at: number;
  readonly length: number;
  /** The paragraph that ends a section keeps its place. */
  readonly closes: boolean;
}

/**
 * The paragraphs that the pages have to show. A cell that goes on with a merge shows none. A row of
 * exact height clips its text, and so does a merge whose last row has one: only that row grows.
 */
function shownParagraphs(part: OoxmlPart, root = named(part.root, 'body')!): readonly Site[] {
  const sites: Site[] = [];
  const visit = (parent: OoxmlElement, repeats = false): void => {
    for (const [at, node] of parent.children.entries()) {
      if (node.kind === 'textValue') continue;
      if (node.localName === 'p') {
        const properties = named(node, 'pPr');
        const length = paragraphTextOf(part, node.id)?.length ?? 0;
        const closes = !!properties && !!named(properties, 'sectPr');
        sites.push({ node, repeats, id: node.id, parent: parent.id, at, length, closes });
      } else if (node.localName === 'tbl') visitTable(node, repeats);
      else if (node.localName !== 'sectPr') visit(node, repeats);
    }
  };
  const visitTable = (table: OoxmlElement, inHeader: boolean): void => {
    const rows = childrenOf(table).filter(
      (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === 'tr'
    );
    const clips = (row: OoxmlElement): boolean => {
      const properties = named(row, 'trPr');
      return attribute(properties && named(properties, 'trHeight'), 'hRule') === 'exact';
    };
    const cellsOf = (row: OoxmlElement): readonly OoxmlElement[] =>
      childrenOf(row).filter(
        (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === 'tc'
      );
    const mergeOf = (cell: OoxmlElement | undefined): 'starts' | 'goes on' | null => {
      const properties = cell && named(cell, 'tcPr');
      const merge = properties && named(properties, 'vMerge');
      if (!merge) return null;
      return attribute(merge, 'val') === 'restart' ? 'starts' : 'goes on';
    };
    for (const [at, row] of rows.entries())
      for (const [column, cell] of cellsOf(row).entries()) {
        const merge = mergeOf(cell);
        if (merge === 'goes on' && at > 0) continue;
        let last = at;
        while (merge && last + 1 < rows.length) {
          if (mergeOf(cellsOf(rows[last + 1]!)[column]) !== 'goes on') break;
          last += 1;
        }
        const properties = named(row, 'trPr');
        const repeats = inHeader || !!(properties && named(properties, 'tblHeader'));
        if (!clips(rows[last]!)) visit(cell, repeats);
      }
  };
  visit(root);
  return sites;
}

type PartsOfText = ReadonlyMap<string, readonly (readonly [from: number, to: number])[]>;

interface Shown {
  /** The parts of each paragraph. A repeated header row shows no new text. */
  readonly parts: PartsOfText;
  /** The same for the paragraphs of the notes. */
  readonly inNotes: PartsOfText;
  /** The numbers that the text shows for notes, and those that the notes start with. */
  readonly numbers: { readonly inText: readonly string[]; readonly atNotes: readonly string[] };
  /** The same for the paragraphs of text boxes. */
  readonly inBoxes: PartsOfText;
  /** How many text boxes and filled shapes each drawing shows. */
  readonly shapes: ReadonlyMap<string, { readonly boxes: number; readonly fills: number }>;
  /** Paragraphs in boxes of a fixed height that their text fills. They hide what comes below. */
  readonly fullBoxes: ReadonlySet<string>;
  /** A box that takes the height of its text is lower than that. */
  readonly tightBox: string | null;
  /** The phonetic guides above the text of each paragraph, in order. */
  readonly guides: ReadonlyMap<string, readonly string[]>;
  /** How often each picture stands on a page. */
  readonly pictures: ReadonlyMap<string, number>;
  /**
   * A line of the running text that stands below its sheet, where nobody sees it. A positioned
   * table can reach there, and so can a row that no page holds.
   */
  readonly offSheet: string | null;
}

function shownOn({ pages }: SemanticLayout): Shown {
  const [parts, inNotes, inBoxes] = [
    new Map<string, [number, number][]>(),
    new Map<string, [number, number][]>(),
    new Map<string, [number, number][]>(),
  ];
  const fullBoxes = new Set<string>();
  let tightBox: string | null = null;
  const pictures = new Map<string, number>();
  const guides = new Map<string, string[]>();
  const [inText, atNotes]: [string[], string[]] = [[], []];
  let offSheet: string | null = null;
  const read = (blocks: readonly BlockFragmentRecord[], into: typeof parts): void => {
    for (const block of blocks) {
      if (block.kind === 'table') {
        for (const row of block.rows)
          if (!row.isHeaderRepeat) for (const cell of row.cells) read(cell.blocks, into);
        continue;
      }
      for (const { range, spans, drawings = [] } of block.lines) {
        drawings.forEach(readDrawing);
        for (const { noteNav, text } of spans)
          if (noteNav?.direction === 'to-note') inText.push(`${noteNav.scopeId} ${text}`);
        const { paragraphId, start, end } = range;
        for (const { guided } of spans) {
          if (!guided) continue;
          const text = guided.guide.parts.map((part) => part.text).join('');
          guides.set(paragraphId, [...(guides.get(paragraphId) ?? []), text]);
        }
        into.set(paragraphId, [...(into.get(paragraphId) ?? []), [start, end]]);
      }
    }
  };
  const shapes = new Map<string, { boxes: number; fills: number }>();
  const readDrawing = (drawing: InlineDrawingRecord | AnchoredDrawingRecord): void => {
    const { drawingNodeId: id, textboxStory: own, groupTextboxStories = [], height } = drawing;
    pictures.set(id, (pictures.get(id) ?? 0) + 1);
    const stories = [...(own ? [own] : []), ...groupTextboxStories.map(({ story }) => story)];
    const components = drawing.vectorShape?.components ?? [];
    shapes.set(id, {
      boxes: stories.length,
      fills:
        components.filter(({ fillHex }) => fillHex !== null).length +
        stories.filter(({ fillHex, chromeByVector }) => fillHex !== null && !chromeByVector).length,
    });
    for (const story of stories) {
      read(story.fragments, inBoxes);
      if (story.extentHeight === undefined && story.flowHeight >= story.contentHeight)
        for (const block of story.fragments)
          if (block.kind === 'paragraph') fullBoxes.add(block.paragraphId);
    }
    const bottom = own ? own.contentOffset.y + own.flowHeight : 0;
    if (own?.extentHeight !== undefined && bottom > height + 0.01)
      tightBox ??= `the text of the box ${id} is ${bottom} high, and the box ${height}`;
  };
  for (const page of pages) {
    const { box, contentBox, fragments, footnotes, endnotes, anchoredDrawings = [] } = page;
    read(fragments, parts);
    for (const area of [footnotes, endnotes])
      for (const { fragments: own, scopeId, mark } of area?.notes ?? []) {
        read(own, inNotes);
        if (mark) atNotes.push(`${scopeId} ${mark}`);
      }
    for (const block of fragments) {
      if (block.kind === 'table' || block.outOfFlow) continue;
      for (const { box: line, range } of block.lines) {
        const middle = contentBox.y - box.y + line.y + line.height / 2;
        if (middle > box.height && range.end > range.start)
          offSheet ??= `${range.paragraphId} stands ${middle} down page ${page.index} of ${box.height}`;
      }
    }
    anchoredDrawings.forEach(readDrawing);
  }
  const numbers = { inText, atNotes };
  const boxes = { inBoxes, shapes, fullBoxes, tightBox };
  return { parts, inNotes, ...boxes, numbers, guides, pictures, offSheet };
}

/** What the pages miss of a text of `length` that stands there `times`, or show too often. */
function faultInText(parts: PartsOfText, id: string, length: number, times = 1): string | null {
  const own = [...(parts.get(id) ?? [])].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const ends = Array.from({ length: times }, () => 0);
  for (const [from, to] of own) {
    // Each part goes on where a copy of the text stopped.
    const copy = ends.indexOf(from);
    const least = Math.min(...ends);
    if (copy >= 0) ends[copy] = to;
    else if (from > least) return `${id} misses ${least} to ${from} of ${length}`;
    else return `${id} shows ${from} to ${to} more than ${times} times`;
  }
  const end = Math.min(...ends);
  return end < length ? `${id} misses ${end} to ${length} of ${length}` : null;
}

function* within(node: OoxmlNode, name: string): Generator<OoxmlElement> {
  if (node.kind === 'textValue') return;
  if (node.localName === name) yield node;
  else for (const child of node.children) yield* within(child, name);
}

const textIn = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textIn).join('');

/** The paragraphs of the text boxes in `node`. */
const boxParagraphs = (part: OoxmlPart, node: OoxmlNode): readonly Site[] =>
  [...within(node, 'txbxContent')].flatMap((content) => shownParagraphs(part, content));

/** Drawings of both kinds: `w:drawing` (ECMA-376 Part 1, 17.3.3.9) and `w:pict` (Part 4, 9.2.2.2). */
const drawingsIn = (node: OoxmlNode): readonly OoxmlElement[] => [
  ...within(node, 'drawing'),
  ...within(node, 'pict'),
];

/** The shapes with a colour of their own, in DrawingML and in VML. */
const filledShapes = (node: OoxmlNode): number =>
  [...within(node, 'spPr')].filter((shape) => named(shape, 'solidFill')).length +
  ['rect', 'shape']
    .flatMap((name) => [...within(node, name)])
    .filter((shape) => attribute(shape, 'fillcolor')).length;

/**
 * What the text boxes of a drawing miss: a box, its colour, or text. A full box may hide the end of
 * its text, and nothing before that.
 */
function faultInBoxes(
  part: OoxmlPart,
  drawing: OoxmlElement,
  { inBoxes, fullBoxes, shapes }: Shown,
  times: number
): string | null {
  const contents = [...within(drawing, 'txbxContent')];
  const { boxes, fills } = shapes.get(drawing.id)!;
  if (boxes < contents.length) return `${boxes} of ${contents.length} boxes are drawn`;
  if (fills < filledShapes(drawing))
    return `${fills} of ${filledShapes(drawing)} shapes have their fill`;
  for (const content of contents) {
    const paragraphs = shownParagraphs(part, content);
    const isFull = paragraphs.some(({ id }) => fullBoxes.has(id));
    let end: string | null = null;
    for (const { id, length } of paragraphs) {
      const own = inBoxes.get(id) ?? [];
      if (end !== null && own.length > 0) return `${id} stands there, but ${end}`;
      const last = Math.max(0, ...own.map(([, to]) => to));
      const isCut = own.length === 0 || last < length;
      if (isCut && isFull) end = `${id} ends at ${last} of ${length}`;
      const fault = faultInText(inBoxes, id, end === null ? length : last, times);
      if (fault) return fault;
    }
  }
  return null;
}

/** The notes that the paragraphs refer to. Each reference has the note once. */
function citedNotes(
  sites: readonly Site[],
  { notes }: SemanticLayoutOptions
): readonly { readonly part: OoxmlPart; readonly note: OoxmlElement; readonly times: number }[] {
  return (['footnote', 'endnote'] as const).flatMap((kind) => {
    const part = kind === 'footnote' ? notes?.footnotesPart : notes?.endnotesPart;
    if (!part) return [];
    const own = [...within(part.root, kind)];
    const cited = sites.flatMap(({ node }) => [...within(node, `${kind}Reference`)]);
    return own.flatMap((note) => {
      const id = attribute(note, 'id');
      const times = cited.filter((reference) => attribute(reference, 'id') === id).length;
      return times > 0 ? [{ part, note, times }] : [];
    });
  });
}

/** What is wrong with the pages, in words; null when they show everything once. */
function faultOf(
  part: OoxmlPart,
  options: SemanticLayoutOptions,
  layout: SemanticLayout
): string | null {
  const shown = shownOn(layout);
  const { parts, inNotes, numbers, pictures } = shown;
  const place = shown.offSheet ?? shown.tightBox;
  if (place) return place;
  const sites = shownParagraphs(part);
  for (const { id, length, node, repeats } of sites) {
    const fault = faultInText(parts, id, length);
    if (fault) return fault;
    const guides = [...within(node, 'ruby')].map((ruby) => textIn(named(ruby, 'rt')!)).join();
    const over = (shown.guides.get(id) ?? []).join();
    if (guides !== over) return `${id} has the guides ${over} of ${guides}`;
    for (const drawing of drawingsIn(node)) {
      const count = pictures.get(drawing.id) ?? 0;
      if (count === 0) return `no page has the picture ${drawing.id}`;
      if (count > 1 && !repeats) return `the picture ${drawing.id} stands on ${count} pages`;
      const inBox = faultInBoxes(part, drawing, shown, count);
      if (inBox) return `text box ${drawing.id}: ${inBox}`;
    }
  }
  for (const { part: own, note, times } of citedNotes(sites, options))
    for (const { id, length } of shownParagraphs(own, note)) {
      const fault = faultInText(inNotes, id, length, times);
      if (fault) return `note ${attribute(note, 'id')}: ${fault}`;
    }
  const [inText, atNotes] = [numbers.inText, numbers.atNotes].map((own) => [...own].sort().join());
  if (inText !== atNotes) return `the text shows ${inText}, and the notes ${atNotes}`;
  return furnitureFault(part, options, layout);
}

/** One edit of a person. Answers what it was, or null when the store refused it. */
function edit(store: TreeDocumentStore, random: (below: number) => number): string | null {
  const own = shownParagraphs(store.part);
  const sites = [...own, ...own.flatMap(({ node }) => boxParagraphs(store.part, node))];
  const site = sites[random(sites.length)]!;
  const { id: paragraphId, length } = site;
  const way = random(10);
  if (way >= 8) {
    const moved = way === 8 ? store.undo() : store.redo();
    return moved ? (way === 8 ? 'undo' : 'redo') : null;
  }
  const offset = random(length + 1);
  const next = sites.find(({ parent, at }) => parent === site.parent && at === site.at + 1);
  const op =
    way < 3
      ? ({
          op: 'insertText',
          paragraphId,
          offset,
          text: 'more words '.repeat(1 + random(12)),
        } as const)
      : way < 5 && length > 1
        ? ({ op: 'deleteText', paragraphId, start: random(length), end: length } as const)
        : way === 5 && next && !site.closes && !next.closes
          ? ({ op: 'joinParagraphs', firstId: paragraphId, secondId: next.id } as const)
          : ({ op: 'splitParagraph', paragraphId, offset } as const);
  return store.transact((change) => void change.apply(op)).ok ? JSON.stringify(op) : null;
}

describe('everything stands on the pages once, after every edit', () => {
  for (const [name, seeds, make] of STORIES)
    test(name, () => {
      let edits = 0;
      for (let seed = 1; seed <= seeds; seed += 1)
        for (const mode of [15, 14]) {
          const { part, options: first, change } = make(seed, mode);
          let options = first;
          const store = new TreeDocumentStore(part);
          const session = createLayoutSession();
          const random = randomFrom(seed * 31 + mode);
          const steps: string[] = [];
          for (let step = 0; step <= STEPS; step += 1) {
            const isOutside = step > 0 && change && random(4) === 0;
            if (isOutside) options = change(options, random);
            const done = step === 0 ? 'open' : isOutside ? 'header' : edit(store, random);
            if (!done) continue;
            steps.push(done);
            if (step > 0) edits += 1;
            const inlineDrawingLayout = options.inlineDrawingLayout && layoutContext(store.part);
            const laidOut = (kept?: typeof session): SemanticLayout =>
              layoutSemanticDocument(store.part, step + 1, {
                ...options,
                ...(inlineDrawingLayout ? { inlineDrawingLayout } : {}),
                ...(kept ? { session: kept } : {}),
              });
            const faultIn = (kept?: typeof session): string | null => {
              try {
                return faultOf(store.part, options, laidOut(kept));
              } catch (error) {
                return `no pages: ${error}`;
              }
            };
            const fault = faultIn(session);
            if (fault) {
              const fresh = faultIn() ? 'too' : 'does not';
              throw new Error(
                `seed ${seed}, mode ${mode}: ${fault}; a new layout ${fresh}\n${steps.join('\n')}`
              );
            }
          }
        }
      expect(edits).toBeGreaterThan(seeds * STEPS);
    });
});
