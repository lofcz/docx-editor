// What the headers and footers of a document have to show, from the rules and not from the layout.
//
// A page shows the stories of the section that its first text belongs to: 'first' on the page that
// the section opens (`w:titlePg`, CT_OnOff, ECMA-376 Part 1, 17.10.6), 'even' on pages with an even
// number (`w:evenAndOddHeaders`, 17.10.1), and 'default' on the others. A kind that the section
// does not have shows nothing. Numbers go on from page to page and start again where a section says
// so (`w:pgNumType/@w:start`, 17.6.12). A blank sheet before an odd or an even page counts, and
// shows nothing.

import type { OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { enumerateDocumentSections, storyBlocks, type SemanticLayout } from '../../index.ts';
import type { PageFurniture } from '../../semantic-layout.ts';
import type { SemanticLayoutOptions } from '../../semantic-layout-options.ts';
import type { HeaderFooterStoryRecord, PageRecord } from '../../semantic-records.ts';
import { furnitureStory } from './document-stories.ts';

interface PlacedPage {
  readonly page: PageRecord;
  readonly section: number;
  readonly number: number;
  readonly opensSection: boolean;
  /** All sections with text on it. The page counts for each of them. */
  readonly holds: ReadonlySet<number>;
}

/** The section and the number of each page. */
function placesOf(part: OoxmlPart, { pages }: SemanticLayout): readonly PlacedPage[] {
  const sections = enumerateDocumentSections(part);
  const sectionOf = new Map<string, number>();
  const opening = new Set<string>();
  let [block, before] = [0, 0];
  for (const { id } of storyBlocks(part)) {
    const at = sections.findIndex(({ blockEndExclusive }) => block < blockEndExclusive);
    if (block === 0 || at !== before) opening.add(id);
    before = at;
    sectionOf.set(id, at);
    block += 1;
  }
  let [section, number] = [-1, 0];
  return pages.map((page): PlacedPage => {
    const all = page.fragments.map((one) =>
      sectionOf.get(one.kind === 'table' ? one.tableId : one.paragraphId)
    );
    const own = all[0] ?? section;
    const first = page.fragments[0];
    // A section that starts below other text opens no page, and the next page is not its first.
    const opensSection =
      first !== undefined &&
      first.fragmentIndex === 0 &&
      opening.has(first.kind === 'table' ? first.tableId : first.paragraphId);
    const start = opensSection ? sections[own]!.properties.pageNumbering?.start : undefined;
    number = start ?? number + 1;
    if (!page.parityBlank) section = own;
    // A section that starts lower on the page and says a number counts from it on the next page.
    const lower = page.fragments
      .slice(1)
      .map((one) => (one.kind === 'table' ? one.tableId : one.paragraphId))
      .filter((id) => opening.has(id));
    const shown = number;
    for (const id of lower)
      number = sections[sectionOf.get(id)!]!.properties.pageNumbering?.start ?? number;
    const holds = new Set(page.parityBlank ? [] : [own, ...all.map((one) => one ?? own)]);
    return { page, section: own, number: shown, opensSection, holds };
  });
}

const LETTERS = { PAGE: 0, NUMPAGES: 1, SECTIONPAGES: 2 } as const;

/** The text of a story with these numbers in its fields, line by line. */
function textWith(part: OoxmlPart, numbers: readonly [number, number, number]): string {
  let text = '';
  let shows = true;
  const visit = (node: OoxmlNode): void => {
    if (node.kind === 'textValue') return;
    const { localName } = node;
    if (localName === 'fldChar') {
      const type = node.attributes.find((one) => one.localName === 'fldCharType')?.value;
      shows = type === 'end' || type === 'begin';
    } else if (localName === 'instrText' || localName === 't') {
      const own = node.children.map((one) => (one.kind === 'textValue' ? one.value : '')).join('');
      if (localName === 'instrText') text += numbers[LETTERS[own.trim() as keyof typeof LETTERS]];
      else if (shows) text += own;
    } else node.children.forEach(visit);
    if (localName === 'p') text += '|';
  };
  visit(part.root);
  return text;
}

const shownText = ({ fragments }: HeaderFooterStoryRecord): string =>
  fragments
    .map((block) =>
      block.kind === 'table'
        ? ''
        : `${block.lines.flatMap(({ spans }) => spans.map(({ text }) => text)).join('')}|`
    )
    .join('');
const plain = (text: string): string => text.replace(/\s+/g, ' ').replaceAll(' |', '|');

/** What is wrong with the headers and footers of the pages, in words. */
export function furnitureFault(
  part: OoxmlPart,
  { sectionFurniture }: SemanticLayoutOptions,
  layout: SemanticLayout
): string | null {
  if (!sectionFurniture) return null;
  const places = placesOf(part, layout);
  const pagesOf = (section: number): number =>
    places.filter(({ holds }) => holds.has(section)).length;
  for (const { page, section, number, opensSection } of places) {
    const furniture = sectionFurniture[section]!;
    const variant =
      furniture.titlePage && opensSection
        ? 'first'
        : furniture.evenAndOddHeaders && number % 2 === 0
          ? 'even'
          : 'default';
    for (const [kind, record, stories] of [
      ['header', page.header, furniture.headers],
      ['footer', page.footer, furniture.footers],
    ] as const) {
      const at = `page ${page.index}, number ${number} of section ${section}, ${variant} ${kind}`;
      const story = page.parityBlank ? undefined : stories.get(variant);
      if (!story || !record) {
        if (story) return `${at}: it is missing`;
        if (record && shownText(record) !== '') return `${at}: ${shownText(record)} stands there`;
        continue;
      }
      const wanted = plain(textWith(story.part!, [number, layout.pages.length, pagesOf(section)]));
      const shown = plain(shownText(record));
      if (shown !== wanted) return `${at}: ${shown} instead of ${wanted}`;
      const { box, contentBox } = page;
      const [top, bottom] = [record.box.y - box.y, record.box.y - box.y + record.box.height];
      const [above, below] = [contentBox.y - box.y, contentBox.y - box.y + contentBox.height];
      if (top < -0.01 || bottom > box.height + 0.01) return `${at}: it leaves the sheet`;
      if (kind === 'header' ? bottom > above + 0.01 : top < below - 0.01)
        return `${at}: it stands on the text, ${top} to ${bottom} beside ${above} to ${below}`;
    }
  }
  return null;
}

/** Another header or footer, or another rule for which of them a page shows. */
export function changedFurniture(
  options: SemanticLayoutOptions,
  random: (below: number) => number
): SemanticLayoutOptions {
  const sections = options.sectionFurniture!;
  const way = random(8);
  const chosen = random(sections.length);
  const change = (furniture: PageFurniture, at: number): PageFurniture => {
    if (way === 0) return { ...furniture, evenAndOddHeaders: !furniture.evenAndOddHeaders };
    if (at !== chosen) return furniture;
    if (way === 1) return { ...furniture, titlePage: !furniture.titlePage };
    const kind = way % 2 === 0 ? 'hdr' : 'ftr';
    const variant = (['default', 'first', 'even'] as const)[random(3)]!;
    const story = furnitureStory(kind, `${kind}${at}${variant}new`, 1 + random(4));
    const name = kind === 'hdr' ? 'headers' : 'footers';
    return { ...furniture, [name]: new Map(furniture[name]).set(variant, story) };
  };
  return { ...options, sectionFurniture: sections.map((own, at) => change(own!, at)) };
}
