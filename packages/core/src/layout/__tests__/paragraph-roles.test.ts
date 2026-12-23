// The style facts of the story index, after changes of the styles and the numbering: equal to an
// index made from nothing, and read only from the paragraphs that use what changed.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  readOoxmlPackage,
  readOoxmlPart,
  bodyStoryRoot,
  stylesPartOf,
  TreePackageStore,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPackage,
} from '@docx-editor.dev/core/store';
import { withPart } from '../../store/package/ooxml-package.ts';
import type { ParagraphRolesOf } from '../../store/story-index/document-changes.ts';
import { effectOf } from '../../store/story-index/list-state.ts';
import { PLAIN_ROLE, type StoryCount } from '../../store/story-index/story-facts.ts';
import { StoryIndexer, type StoryIndex } from '../../store/story-index/story-index.ts';
import { selectBlocks } from '../../store/story-index/story-places.ts';
import { createParagraphRoles } from '../paragraph-roles.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const EMPTY = resolve(import.meta.dir, '../../../../../e2e/fixtures/empty.docx');

const style = (id: string, content: string, type = 'paragraph', attributes = '') =>
  `<w:style w:type="${type}" w:styleId="${id}"${attributes}><w:name w:val="${id}"/>${content}</w:style>`;
const STYLES = {
  Normal: style('Normal', '', 'paragraph', ' w:default="1"'),
  Title: style('Title', '<w:pPr><w:pageBreakBefore/><w:outlineLvl w:val="0"/></w:pPr>'),
  Keep: style('Keep', '<w:basedOn w:val="Base"/>'),
  Base: style('Base', '<w:pPr><w:keepNext/></w:pPr>'),
  Quiet: style('Quiet', '<w:rPr><w:vanish/></w:rPr>'),
  Loud: style('Loud', '<w:rPr><w:vanish/></w:rPr>', 'character'),
  Framed: style('Framed', '<w:pPr><w:framePr w:w="900"/></w:pPr>'),
};
const stylesXml = (styles: Record<string, string>) =>
  `<w:styles xmlns:w="${W}">${Object.values(styles).join('')}</w:styles>`;

function partFrom(xml: string, like: { name: string; contentType: string }) {
  const read = readOoxmlPart(xml, { name: like.name, contentType: like.contentType });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
function open(body: readonly string[]): OoxmlPackage {
  const loaded = readOoxmlPackage(new Uint8Array(readFileSync(EMPTY)));
  if (!loaded.ok) throw new Error(loaded.reason);
  const main = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
  const document = partFrom(
    `<w:document xmlns:w="${W}"><w:body>${body.join('')}<w:sectPr/></w:body></w:document>`,
    main
  );
  return withStyles(withPart(loaded.package, document), STYLES);
}
const withStyles = (pkg: OoxmlPackage, styles: Record<string, string>) =>
  withPart(pkg, partFrom(stylesXml(styles), stylesPartOf(pkg)!));

const p = (text: string, properties = '') =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const styled = (text: string, id: string, more = '') => p(text, `<w:pStyle w:val="${id}"/>${more}`);

const FACTS: readonly StoryCount[] = ['headings', 'pageBreaks', 'keepsNext', 'hidden', 'frames'];
const paragraphText = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(paragraphText).join('');

/** For each fact, the texts of the paragraphs that hold it. */
function holders(index: StoryIndex) {
  return Object.fromEntries(
    FACTS.map((fact) => [
      fact,
      [...selectBlocks(index, (facts) => facts[fact] > 0)].map(({ node }) =>
        paragraphText(node)
          .replace(/.*"value":"(\w+)","?.*/, '$1')
          .slice(0, 20)
      ),
    ])
  );
}

/** A store whose role reader counts the paragraphs it is asked for. */
function followed(pkg: OoxmlPackage) {
  const store = new TreePackageStore(pkg, pkg.parts.get(pkg.mainDocumentPart)!);
  const roles = createParagraphRoles();
  const reads = { count: 0 };
  const counted: ParagraphRolesOf = (version) => {
    const reader = roles(version);
    return Object.assign(Object.create(reader) as typeof reader, {
      of: (paragraph: Parameters<typeof reader.of>[0]) => {
        reads.count += 1;
        return reader.of(paragraph);
      },
      changedSince: (earlier: object) => reader.changedSince(Object.getPrototypeOf(earlier)),
    });
  };
  store.readParagraphRoles(counted);
  const body = () =>
    bodyStoryRoot(store.currentPackage().parts.get(pkg.mainDocumentPart)!) as OoxmlElement;
  const plain = (index: StoryIndex): unknown =>
    index.blocks
      .toArray()
      .map(({ node, facts, content }) => [
        node.id,
        FACTS.map((fact) => facts[fact]),
        content && plain(content),
      ]);
  return {
    store,
    reads,
    body,
    index: () => store.storyIndex(body()),
    /** The followed index equals one that a new reader makes from nothing. */
    check() {
      const fresh = new StoryIndexer(createParagraphRoles()(store.currentPackage())).of(body());
      expect(plain(store.storyIndex(body()))).toEqual(plain(fresh));
    },
    restyle(styles: Record<string, string>) {
      const before = store.currentPackage();
      store.installPackageSnapshot(withStyles(before, styles));
      store.adoptPackageUnit(before);
      store.publishStoryWrite({ ...store.lastModelChange!, dirty: [] });
    },
  };
}

test('reads what the styles say of a paragraph', () => {
  const { index } = followed(
    open([
      p('plain'),
      styled('title', 'Title'),
      styled('titleOff', 'Title', '<w:pageBreakBefore w:val="0"/><w:outlineLvl w:val="9"/>'),
      styled('keep', 'Keep'),
      styled('keepOff', 'Keep', '<w:keepNext w:val="0"/>'),
      p('keepDirect', '<w:keepNext/>'),
      styled('quiet', 'Quiet'),
      styled('markStyle', 'Normal', '<w:rPr><w:rStyle w:val="Loud"/></w:rPr>'),
      p('markDirect', '<w:rPr><w:vanish/></w:rPr>'),
      styled('framed', 'Framed'),
      `<w:tbl><w:tblPr/><w:tr><w:tc>${styled('cell', 'Keep')}</w:tc></w:tr></w:tbl>`,
    ])
  );
  expect(holders(index())).toEqual({
    headings: ['title'],
    pageBreaks: ['title'],
    keepsNext: ['keep', 'keepDirect', 'cell'],
    hidden: ['quiet', 'markStyle', 'markDirect'],
    frames: ['framed'],
  });
});

test('what no reader read cannot be taken for zero', () => {
  const pkg = open([p('plain')]);
  const main = pkg.parts.get(pkg.mainDocumentPart)!;
  const body = bodyStoryRoot(main) as OoxmlElement;
  expect(() => new TreePackageStore(pkg, main).storyIndex(body)).toThrow('needs a reader');
  // A reader of the styles that does not read the numbering.
  const roles = {
    of: () => ({ ...PLAIN_ROLE, list: undefined }),
    changedSince: () => null,
    continuedCells: () => new Set<string>(),
  };
  const { summary } = new StoryIndexer(roles).of(body).blocks;
  expect(summary.paragraphs).toBe(1);
  expect(() => effectOf(summary.lists, 0)).toThrow('not read yet');
});

describe('a change of the styles in a story of 4,000 paragraphs', () => {
  const pkg = open(
    Array.from({ length: 4000 }, (_, at) =>
      at % 1000 === 7
        ? styled(`k${at}`, 'Keep')
        : at % 500 === 3
          ? styled(`t${at}`, 'Title')
          : p('x')
    )
  );

  test('reads the paragraphs of the styles that say something else', () => {
    const { index, reads, restyle, check, store } = followed(pkg);
    index();
    expect(index().blocks.summary.keepsNext).toBe(4);
    reads.count = 0;
    // The style that Keep is based on.
    restyle({ ...STYLES, Base: style('Base', '<w:pPr><w:outlineLvl w:val="2"/></w:pPr>') });
    expect(index().blocks.summary.keepsNext).toBe(0);
    expect(index().blocks.summary.headings).toBe(12);
    expect(reads.count).toBe(4);
    check();
    store.undo();
    expect(index().blocks.summary.keepsNext).toBe(4);
    expect(reads.count).toBe(8);
    check();
  });

  test('reads nothing when a style changes its colour, or a new style comes', () => {
    const { index, reads, restyle, check } = followed(pkg);
    index();
    reads.count = 0;
    restyle({
      ...STYLES,
      Title: STYLES.Title.replace('</w:pPr>', '</w:pPr><w:rPr><w:color w:val="FF0000"/></w:rPr>'),
      New: style('New', '<w:pPr><w:keepNext/></w:pPr>'),
    });
    index();
    expect(reads.count).toBe(0);
    check();
  });

  test('starting a list reads the paragraphs it touches', () => {
    const { index, reads, body, store, check } = followed(pkg);
    index();
    reads.count = 0;
    const ids = body()
      .children.slice(100, 103)
      .map((node) => node.id);
    const numbered = store.transact({ kind: 'body' }, (ctx) => {
      ctx.applyPackage((current) => withStyles(current, STYLES));
      for (const paragraphId of ids)
        ctx.apply({ op: 'setListNumbering', paragraphId, numId: '1', level: 0 });
    });
    expect(numbered.ok).toBe(true);
    index();
    // The old and the new version of each touched paragraph.
    expect(reads.count).toBeLessThanOrEqual(2 * ids.length);
    check();
  });
});
