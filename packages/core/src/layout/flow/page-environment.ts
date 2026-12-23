// What a page has from its place among the pages: the sheet and its margins, the room of its
// header and footer, and the header and footer themselves.
//
// A place is a section, a displayed number, and whether the page is the first sheet of its
// section. Nothing else decides, so one function answers for any page at any time. The body
// reads only the environment. Page numbers and header text are read when the page is shown, and
// a change of them fills no page again unless a header or footer gets another height.

import type { FieldPageContext } from '../field-page-furniture.ts';
import {
  furnitureHeightFollowsPage,
  furnitureStoryHeight,
  heightFollowsPageCount,
  withFurniturePageCount,
  type CountedPageFurniture,
} from '../furniture-page-count.ts';
import { exclusionLayoutToken } from '../drawing-exclusion.ts';
import type { HeaderFooterStoryLayout } from '../hf-layout.ts';
import { geometryOnPage, type PageGeometry } from '../page-geometry.ts';
import {
  createPageContentInsets,
  headerFooterVariantFor,
  type PageContentInsets,
  type PageFurniture,
} from '../page-furniture-insets.ts';
import { sectionNeedsParitySheet } from '../page-parity-sheet.ts';
import { createSectionPageFurniture } from '../section-page-furniture.ts';
import type { SectionProperties } from '../section-properties.ts';
import type { LayoutBox, PageRecord } from '../semantic-records.ts';
import { headerFooterVariantCanPaint } from '../../store/package/hf-references.ts';
import type { PageCounts, PageFill } from './page-entry.ts';
import type { FlowBlock, PageContent, PageEnvironment } from './page-filler.ts';
import type { RunningHeaders, RunningStory } from './running-headers.ts';
import { sidesRead, standingZones, type Sides, type StandingPlace } from './standing-zones.ts';
import type { PageHolds } from './story-flow.ts';

/** One section as its pages see it. */
export interface PageSection {
  readonly id: string;
  readonly properties: SectionProperties;
  /** From `geometryOfSection` with the margin settings of the document. */
  readonly geometry: PageGeometry;
  /** Header and footer stories; with `withFurniturePageCount` once a page count is known. */
  readonly furniture?: PageFurniture;
  /** How footnotes count (`w:footnotePr/w:numRestart`, ECMA-376 Part 1, 17.11.19). */
  readonly notesRestart: PageEnvironment['notesRestart'];
}

export interface PagePlace {
  readonly section: PageSection;
  /** The displayed number. */
  readonly number: number;
  /** The first sheet that the section has for itself. It shows the `first` variant. */
  readonly firstOfSection: boolean;
  /** Its place among the sheets, from 1. Only odd or even counts, for some objects of a header. */
  readonly sheetNumber?: number;
}

/** Sheet edge to header or footer when the section says nothing: 720 twips (17.6.11). */
const DEFAULT_FURNITURE_DISTANCE = 36;

/**
 * The rules count pages from the first sheet of a section. For them a page is number 0 of its
 * section or number 1, because every later page of a section follows the same rules.
 */
const localIndex = ({ firstOfSection }: PagePlace): 0 | 1 => (firstOfSection ? 0 : 1);

function insetsAt(place: PagePlace, sheetIndex = 0): PageContentInsets {
  const { geometry, furniture } = place.section;
  const index = localIndex(place);
  return createPageContentInsets({
    ...(furniture ? { furniture } : {}),
    pageHeight: geometry.height,
    marginTop: geometry.margin.top,
    marginBottom: geometry.margin.bottom,
    headerDistance: geometry.headerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    footerDistance: geometry.footerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    pageIndexStart: sheetIndex - index,
    pageNumberStart: place.number - index,
  })(index);
}

/**
 * What an environment reads of the page number: nothing, whether it is even, or its value. The
 * value counts only where a header is sized with the number that it shows.
 */
export function numberRead(section: PageSection): NumberRead {
  let read = numbersRead.get(section);
  if (!read) numbersRead.set(section, (read = readOfNumber(section)));
  return read;
}
type NumberRead = 'nothing' | 'parity' | 'value';
const numbersRead = new WeakMap<PageSection, NumberRead>();

function readOfNumber({ geometry, furniture }: PageSection): NumberRead {
  if (furniture) {
    const count = (furniture as CountedPageFurniture).pageCount;
    for (const stories of [furniture.headers, furniture.footers])
      for (const story of stories.values())
        if (furnitureHeightFollowsPage(story, count)) return 'value';
    if (headerFooterVariantCanPaint(furniture, 'even')) return 'parity';
  }
  return geometry.evenPageMargin ? 'parity' : 'nothing';
}

/** Equal keys mean that the body of a page has the same room. */
function environmentKey(environment: Omit<PageEnvironment, 'key'>): string {
  const { geometry, variant, headerBottom, footerTop, notesRestart, standing } = environment;
  const room = [geometry, variant, headerBottom, footerTop, notesRestart];
  return JSON.stringify(standing ? [...room, exclusionLayoutToken(standing)] : room);
}

/** Where the objects of the header and footer stand, or null when the section has no header. */
function standingPlace(place: PagePlace, insets: PageContentInsets): StandingPlace | null {
  const { geometry, furniture } = place.section;
  if (!furniture) return null;
  return {
    furniture,
    geometry,
    headerDistance: geometry.headerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    footerDistance: geometry.footerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    index: localIndex(place),
    insets,
  };
}
const odd = (number: number): 0 | 1 => (number % 2 === 0 ? 0 : 1);
const sidesOf = ({ number, sheetNumber = 1 }: PagePlace): Sides => ({
  number: odd(number),
  sheet: odd(sheetNumber),
});

const environments = new WeakMap<PageSection, Map<string, PageEnvironment>>();
/** Numbers that size a header give a section one environment for each page. */
const MAX_ENVIRONMENTS = 64;

/** `below`: room that the page keeps between its header and its text. */
export function environmentOf(place: PagePlace, below = 0): PageEnvironment {
  const { section, number, firstOfSection } = place;
  const sides = sidesOf(place);
  const read = numberRead(section) === 'value' ? number : sides.number;
  const name = `${firstOfSection} ${read} ${sides.sheet} ${below}`;
  let known = environments.get(section);
  if (!known) environments.set(section, (known = new Map()));
  let environment = known.get(name);
  if (!environment) {
    if (known.size >= MAX_ENVIRONMENTS) known.clear();
    known.set(name, (environment = environmentAt(place, below)));
  }
  return environment;
}

function environmentAt(place: PagePlace, below: number): PageEnvironment {
  const { section, number } = place;
  const geometry = geometryOnPage(section.geometry, number);
  const { margin } = geometry;
  const { furniture } = section;
  const index = localIndex(place);
  const variant = headerFooterVariantFor(furniture, number - index, index);
  const own = insetsAt(place);
  const insets = below > 0 ? { ...own, top: own.top + below, height: own.height - below } : own;
  const objects = standingPlace(place, insets);
  const standing = objects ? standingZones(objects, sidesOf(place)) : [];
  const environment = {
    section: section.id,
    geometry,
    // The variant of an odd page has no name of its own in the file (ST_HdrFtr, 17.18.36).
    variant:
      variant === 'default' && furniture && headerFooterVariantCanPaint(furniture, 'even')
        ? ('odd' as const)
        : variant,
    headerBottom: insets.top - margin.top,
    footerTop: insets.bottom - margin.bottom,
    notesRestart: section.notesRestart,
    ...(standing.length > 0 ? { standing } : {}),
  };
  return { key: environmentKey(environment), ...environment };
}

const countedSections = new WeakMap<
  PageSection,
  { readonly pageCount: number; readonly section: PageSection }
>();
function countedSection(section: PageSection, pageCount: number): PageSection {
  if (!section.furniture) return section;
  let known = countedSections.get(section);
  if (known?.pageCount !== pageCount) {
    const furniture = withFurniturePageCount(section.furniture, pageCount);
    known = { pageCount, section: furniture ? { ...section, furniture } : section };
    countedSections.set(section, known);
  }
  return known.section;
}

const sameFurniture = (left: PageFurniture | undefined, right: PageFurniture | undefined) => {
  if (left === right) return true;
  if (!left || !right) return false;
  const sameStories = (one: PageFurniture['headers'], other: PageFurniture['headers']): boolean =>
    one.size === other.size && [...one].every(([variant, story]) => other.get(variant) === story);
  return (
    left.titlePage === right.titlePage &&
    left.evenAndOddHeaders === right.evenAndOddHeaders &&
    sameStories(left.headers, right.headers) &&
    sameStories(left.footers, right.footers)
  );
};

/**
 * `section`, or the one of the version before when it says the same. What pages have from their
 * section is kept with the object, so a section that did not change is not asked again.
 */
export function sameSection(before: PageSection | undefined, section: PageSection): PageSection {
  if (!before) return section;
  const sameData = (left: unknown, right: unknown): boolean =>
    left === right || JSON.stringify(left) === JSON.stringify(right);
  return before.id === section.id &&
    before.notesRestart === section.notesRestart &&
    sameFurniture(before.furniture, section.furniture) &&
    sameData(before.properties, section.properties) &&
    sameData(before.geometry, section.geometry)
    ? before
    : section;
}

/** The pages of a document from their places. */
export class PageEnvironments {
  constructor(
    private readonly sections: ReadonlyMap<string, PageSection>,
    /**
     * Runs of endnotes (`end-notes.ts`): the section whose sheets they go on, and the room that
     * a page keeps at its top when it starts inside the run.
     */
    private readonly runs: ReadonlyMap<string, { readonly after: string; readonly top: number }>,
    /** Even and odd pages differ in the document (`w:evenAndOddHeaders`, `w:mirrorMargins`). */
    private readonly facingPages: boolean,
    /** Set when a header shows text of its page (`STYLEREF`). */
    private readonly running: {
      readonly headers: RunningHeaders;
      readonly story: RunningStory;
    } | null = null
  ) {}

  /**
   * The same pages with headers and footers sized for a document of `pageCount` pages. Without a
   * count they have the size of the text that the file holds.
   */
  counted(pageCount: number): PageEnvironments {
    const sections = new Map(
      [...this.sections].map(([id, section]) => [id, countedSection(section, pageCount)] as const)
    );
    return new PageEnvironments(sections, this.runs, this.facingPages, this.running);
  }

  /**
   * What the environments follow from beside the text of the pages (`headersSince`). The same
   * list gives each place the same environment.
   */
  get rooms(): readonly unknown[] {
    return [
      this.facingPages,
      this.running?.headers,
      ...this.sections.values(),
      ...[...this.runs].flatMap(([id, { after, top }]) => [id, after, top]),
    ];
  }

  /** The page count can give a header or a footer another height (`page-count-flow.ts`). */
  get sizedByCount(): boolean {
    return [...this.sections.values()].some(({ furniture }) =>
      [...(furniture?.headers.values() ?? []), ...(furniture?.footers.values() ?? [])].some(
        heightFollowsPageCount
      )
    );
  }

  /** For `FlowStory.sizedByNumber`. */
  get sizedByNumber(): boolean {
    return [...this.sections.values()].some((section) => numberRead(section) === 'value');
  }

  /** The page that starts in `section`, at its first block or later. */
  of(section: string, counts: PageCounts, opensSection: boolean): PageEnvironment {
    const run = this.runs.get(section);
    const place = this.placeOf(section, counts, opensSection);
    const start =
      opensSection && !run ? sectionStart(place.section, counts, this.facingPages) : null;
    const objects = standingPlace(place, insetsAt(place));
    const sides = objects ? sidesRead(objects, sidesOf(place)) : {};
    const parity =
      start?.restart === undefined && (sides.number || numberRead(place.section) !== 'nothing')
        ? { parity: odd(place.number) }
        : {};
    const sheetParity = sides.sheet ? { sheetParity: (counts.index % 2) as 0 | 1 } : {};
    const top = run && !opensSection ? run.top : 0;
    const own = {
      section,
      sheet: (counts.index % 2) as 0 | 1,
      ...(start?.needsBlank ? { needsBlank: true as const } : {}),
      place: {
        ...(start?.restart === undefined ? {} : { restart: start.restart }),
        ...start?.read,
        ...parity,
        ...sheetParity,
      },
    };
    const around = (on: PagePlace): PageEnvironment => ({ ...environmentOf(on, top), ...own });
    const { running } = this;
    const { furniture } = place.section;
    if (!running || !furniture) return around(place);
    const count = (furniture as CountedPageFurniture).pageCount;
    const headerIn = ({ variant }: PageEnvironment, { headers }: PageFurniture) =>
      headers.get(variant === 'odd' ? 'default' : variant);
    /** The page with room for a header of `height`, and what it asks for once it is filled. */
    const withRoom = (
      shows: PageFurniture,
      height: number,
      settle: (needs: number, shows: PageFurniture) => PageEnvironment | null
    ): PageEnvironment => ({
      ...around({
        ...place,
        section: { ...place.section, furniture: withHeaderHeight(shows, height, place.number) },
      }),
      settle: (placed) => {
        const text = running.headers.furnitureWith(
          furniture,
          running.headers.valuesOn(placed, running.story),
          fieldsOn(place)
        );
        return settle(headerIn(saved, text)?.flowHeight ?? 0, text);
      },
    });
    const saved = around(place);
    // The room grows with the text of the page. A page that then needs less is tried once with
    // less, and goes back to the larger room when that does not hold.
    const grown = (text: PageFurniture, room: number): PageEnvironment =>
      withRoom(text, room, (needs, shows) => {
        if (needs > room) return grown(shows, needs);
        if (needs === room) return null;
        return withRoom(shows, needs, (again) =>
          again <= needs ? null : withRoom(text, room, () => null)
        );
      });
    // The first fill has the header that the file holds.
    const header = headerIn(saved, furniture);
    const room = header ? furnitureStoryHeight(header, place.number, count) : 0;
    return withRoom(furniture, room, (needs, shows) =>
      needs === room ? null : grown(shows, needs)
    );
  }

  /**
   * For `StoryFlow.follow`, when blocks `was` of the version `before` became `now`: whether the
   * header of a page takes the height it took. Undefined when no header shows other text.
   */
  headersSince(
    before: PageEnvironments,
    was: readonly FlowBlock[],
    now: readonly FlowBlock[]
  ): PageHolds | undefined {
    const { running } = this;
    if (!running || !before.running) return undefined;
    const { headers } = running;
    if (!headers.showsNumbers && headers.sameTexts(was, now)) return undefined;
    return (section, counts, opensSection, { placed }) => {
      const place = this.placeOf(section, counts, opensSection);
      const { furniture } = place.section;
      if (!furniture) return true;
      const { variant } = environmentOf(place);
      const heightIn = (story: RunningStory): number | undefined =>
        headers
          .furnitureWith(furniture, headers.valuesOn(placed, story), fieldsOn(place))
          .headers.get(variant === 'odd' ? 'default' : variant)?.flowHeight;
      return heightIn(before.running!.story) === heightIn(running.story);
    };
  }

  /**
   * The sheet that the page shows around its text. `content` is the filled page, for a header
   * that shows its text and for the room that the header had.
   */
  sheet(
    section: string,
    counts: PageCounts,
    opensSection: boolean,
    fields: PageFields,
    content?: PageContent
  ) {
    const place = this.placeOf(section, counts, opensSection);
    return withArea(sheetOf(this.withTextOf(place, fields, content), fields), content);
  }

  /** The sheet without its header and footer. */
  frame(section: string, counts: PageCounts, opensSection: boolean, content: PageContent) {
    const place = this.placeOf(section, counts, opensSection);
    const sheetNumber = counts.index + 1;
    const fields = { pageNumber: place.number, pageCount: sheetNumber, sheetNumber };
    const own = content.area ? place : this.withTextOf(place, fields, content);
    return withArea(frameOf(own, sheetNumber - 1), content);
  }

  /** The place with the headers that show text of the page. */
  private withTextOf(place: PagePlace, fields: PageFields, content?: PageContent): PagePlace {
    const { running } = this;
    const { furniture } = place.section;
    if (!running || !furniture || !content) return place;
    const values = running.headers.valuesOn(content.placed, running.story);
    const shows = running.headers.furnitureWith(furniture, values, fields);
    return { ...place, section: { ...place.section, furniture: shows } };
  }

  private placeOf(id: string, counts: PageCounts, opensSection: boolean): PagePlace {
    const run = this.runs.get(id);
    const section = this.sections.get(run?.after ?? id);
    if (!section) throw new Error(`No section ${id}`);
    const firstOfSection = opensSection && !run;
    const restart = firstOfSection ? section.properties.pageNumbering?.start : undefined;
    const sheetNumber = counts.index + 1;
    return { section, number: restart ?? counts.number, firstOfSection, sheetNumber };
  }
}

/** Furniture whose stories have their heights: this one for headers, footers by the page count. */
function withHeaderHeight(
  { pageCount, titlePage, evenAndOddHeaders, headers, footers }: CountedPageFurniture,
  headerHeight: number,
  pageNumber: number
): PageFurniture {
  const sized = (
    stories: PageFurniture['headers'],
    heightOf: (story: HeaderFooterStoryLayout) => number
  ): PageFurniture['headers'] =>
    new Map(
      [...stories].map(
        ([name, story]) => [name, { ...story, flowHeight: heightOf(story) }] as const
      )
    );
  return {
    titlePage,
    evenAndOddHeaders,
    headers: sized(headers, () => headerHeight),
    footers: sized(footers, (story) => furnitureStoryHeight(story, pageNumber, pageCount)),
  };
}

/** What the numbers in a header show at a place, to take its height. */
function fieldsOn({ section, number }: PagePlace): FieldPageContext {
  const format = section.properties.pageNumbering?.fmt;
  return {
    pageNumber: number,
    pageCount: (section.furniture as CountedPageFurniture | undefined)?.pageCount ?? number,
    ...(format ? { format } : {}),
  };
}

/** The values that the fields of a header or footer show on one page. */
export type PageFields = FieldPageContext & { readonly sheetNumber: number };

type SheetFrame = Pick<PageRecord, 'box' | 'contentBox' | 'pageBorders'>;

const sheetBox = ({ width, height }: PageGeometry): LayoutBox => ({ x: 0, y: 0, width, height });

/** The room that the header had while the page was filled. */
const withArea = <Sheet extends SheetFrame>(sheet: Sheet, content?: PageContent): Sheet => {
  const area = content?.area;
  if (!area) return sheet;
  return { ...sheet, contentBox: { ...sheet.contentBox, y: area.top, height: area.height } };
};

function furnitureAt(place: PagePlace, sheetIndex: number, fields?: PageFields) {
  const { section, number } = place;
  const { geometry, furniture, properties } = section;
  const index = localIndex(place);
  return createSectionPageFurniture({
    ...(furniture ? { furniture } : {}),
    geometry,
    headerDistance: geometry.headerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    footerDistance: geometry.footerDistance ?? DEFAULT_FURNITURE_DISTANCE,
    pageIndexStart: sheetIndex - index,
    pageNumberStart: number - index,
    contentWidth: geometry.width - geometry.margin.left - geometry.margin.right,
    insetsFor: () => insetsAt(place, sheetIndex),
    ...(fields ? { fields } : {}),
    ...(properties.pageBorders ? { pageBorders: properties.pageBorders } : {}),
  });
}

/** The sheet of a page and the area of its text, with the corner of the sheet at the origin. */
function frameOf(place: PagePlace, sheetIndex: number): SheetFrame {
  const { geometry } = place.section;
  const { insets, contentLeft, pageBorders } = furnitureAt(place, sheetIndex).shellAt(
    localIndex(place)
  );
  return {
    box: sheetBox(geometry),
    contentBox: {
      x: contentLeft ?? geometry.margin.left,
      y: insets.top,
      width: geometry.width - geometry.margin.left - geometry.margin.right,
      height: insets.height,
    },
    ...(pageBorders ? { pageBorders } : {}),
  };
}

/** The sheet of a page without its body. */
export function sheetOf(
  place: PagePlace,
  fields: PageFields
): SheetFrame & Pick<PageRecord, 'header' | 'footer'> {
  const sheetIndex = fields.sheetNumber - 1;
  const { furnitureFor } = furnitureAt(place, sheetIndex, fields);
  const box = sheetBox(place.section.geometry);
  const header = furnitureFor('header', localIndex(place), box);
  const footer = furnitureFor('footer', localIndex(place), box);
  return {
    ...frameOf(place, sheetIndex),
    ...(header ? { header } : {}),
    ...(footer ? { footer } : {}),
  };
}

/** What the first page of a section says about the sheet before it. */
export interface SectionStart {
  /** The number that the section restarts at (`w:pgNumType/@w:start`, 17.6.12). */
  readonly restart?: number;
  /**
   * A blank sheet stands before the section, so that it opens on an odd or an even page
   * (`page-parity-sheet.ts`). It counts in the numbers and holds nothing.
   */
  readonly needsBlank: boolean;
  /** What the answer read of the page's place, for the page and for the blank sheet. */
  readonly read: Pick<PageFill<unknown>, 'parity' | 'sequenceParity' | 'sheetParity'>;
}

/** How a section opens a new sheet at a place, as if no blank sheet stood before it yet. */
export function sectionStart(
  { properties: { breakType, pageNumbering } }: PageSection,
  counts: PageCounts,
  facingPages: boolean
): SectionStart {
  const restart = pageNumbering?.start;
  const isExplicit = breakType === 'oddPage' || breakType === 'evenPage';
  const parity = (count: number): 0 | 1 => (count % 2 === 0 ? 0 : 1);
  const read =
    restart === undefined
      ? isExplicit
        ? { parity: parity(counts.number) }
        : {}
      : !facingPages
        ? {}
        : isExplicit
          ? { sheetParity: parity(counts.index) }
          : { sequenceParity: parity(counts.sequence) };
  return {
    ...(restart === undefined ? {} : { restart }),
    needsBlank: sectionNeedsParitySheet({
      breakType,
      restart,
      nextDisplayed: counts.number,
      nextParity: counts.sequence,
      sheetIndex: counts.index,
      evenAndOddHeaders: facingPages,
    }),
    read,
  };
}
