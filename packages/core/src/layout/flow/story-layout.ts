// A commit of the body as published pages, through the page flow alone.
//
// The story is prepared section by section and filled in one page tree. A story with something
// that the filler does not place yet goes to the old driver as a whole (`legacy-routes.ts`).

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { visibleBody } from '../content-control-collapse-flow.ts';
import { finalizePageFieldProjection } from '../field-projection.ts';
import { createLayoutSession, type LayoutSession } from '../layout-session.ts';
import type { LayoutSteps } from '../layout-steps.ts';
import { relabelListMarkers } from '../list-marker-reuse.ts';
import { emptySectionNeedsBlankPage, furnitureForSection } from '../section-furniture.ts';
import { buildPageRefHits, provisionalNoteMarks } from '../note-marks.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import { paragraphSectionIndexOf, referenceScope } from '../note-paragraph-section-index.ts';
import type { NoteMarkContext } from '../note-projection.ts';
import type { PageRefHit } from '../note-ref-hit.ts';
import { collectBodyNoteReferences } from '../note-reference-visibility.ts';
import { documentHasFacingPages, geometryForLayout } from '../page-margin-settings.ts';
import { markBodyOnlyPages } from '../previous-body-pages.ts';
import { DEFAULT_REVISION_DISPLAY_MODE } from '../revision-projection.ts';
import { samePageSize } from '../continuous-section-sheet.ts';
import { endnotesFollowTable, sectionEndnoteContext } from '../section-endnotes.ts';
import { sectionMarksJoiningBreakSheet } from '../section-mark-break.ts';
import { sectionPass, type PassedSection } from '../section-pass.ts';
import {
  DEFAULT_SECTION_PROPERTIES,
  sectionLineGridPt,
  type DocumentSection as SectionOfPart,
} from '../section-properties.ts';
import type { SemanticLayoutOptions } from '../semantic-layout-options.ts';
import {
  DEFAULT_PAGE_GEOMETRY,
  type PageGeometry,
  type PageRecord,
  type SemanticLayout,
} from '../semantic-records.ts';
import { DocumentFlow, type DocumentSection, type FlowDocument } from './document-flow.ts';
import { endNoteRuns } from './end-notes.ts';
import { countRoute, type LegacyFlowFeature } from './legacy-routes.ts';
import { NoteStories } from './note-stories.ts';
import { sameSection, type PageSection } from './page-environment.ts';
import { PageNoteMarks } from './page-note-marks.ts';
import { RunningHeaders } from './running-headers.ts';

/**
 * Pages that are filled before the first report to a host that names no page of its view; each
 * later one waits for twice as many. With fewer pages than this left, nobody is told of the view.
 */
const PAGES_PER_REPORT = 8;

/** What a session keeps of the story between two commits. */
export interface StoryState {
  readonly flow: DocumentFlow;
  readonly sections: LayoutSession[];
  /** What the pages have from each section, by its number. */
  readonly pages: PageSection[];
  notes: { readonly input: NotesLayoutInput; readonly hits: string; stories: NoteStories } | null;
}

export interface StoryInput {
  readonly part: OoxmlPart;
  readonly revision: number;
  readonly blocks: readonly OoxmlElement[];
  readonly sections: readonly SectionOfPart[];
  readonly options: SemanticLayoutOptions;
  readonly notes: NotesLayoutInput | undefined;
}

/** The first thing in the section that the page flow does not place yet, or null. */
function legacyFeatureOf({ features }: PassedSection): LegacyFlowFeature | null {
  return features.floatingTables > 0 ? 'positioned-tables' : null;
}

/** Short data that is read from the document for every version. */
const NOTE_PROPERTIES: ReadonlySet<string> = new Set<keyof NotesLayoutInput>([
  'listedSpecialFootnoteIds',
  'footnotePropsBySection',
  'endnotePropsBySection',
  'documentFootnoteProps',
  'documentEndnoteProps',
  'lineGridPitchBySection',
]);

const sameInput = (left: NotesLayoutInput, right: NotesLayoutInput): boolean => {
  const [before, after] = [Object.entries(left), right as unknown as Record<string, unknown>];
  return (
    before.length === Object.keys(right).length &&
    before.every(
      ([key, value]) =>
        typeof value === 'function' ||
        Object.is(value, after[key]) ||
        // Two contexts with one token show every field alike (`RefFieldContext`).
        (key === 'refFields' && left.refFields?.valuesToken === right.refFields?.valuesToken) ||
        (NOTE_PROPERTIES.has(key) && JSON.stringify(value) === JSON.stringify(after[key]))
    )
  );
};

interface StoryNotes {
  /** References that stand on a page: those in folded content controls do not. */
  readonly hits: readonly PageRefHit[];
  readonly marks: NoteMarkContext;
}

function notesOf({ part, sections, options, notes }: StoryInput): StoryNotes | null {
  if (!notes) return null;
  const mode = options.displayMode ?? DEFAULT_REVISION_DISPLAY_MODE;
  const authors = options.revisionAuthorFilter;
  const references = collectBodyNoteReferences(part, mode, authors);
  if (references.length === 0) return null;
  const hits = buildPageRefHits(
    references,
    paragraphSectionIndexOf(
      part,
      sections,
      mode,
      authors,
      options.session,
      options.styleCascade,
      options.numberingIndex,
      referenceScope(notes, references)
    )
  );
  const hidden = options.contentControlCollapse?.hiddenIds;
  return {
    hits: hidden ? hits.filter(({ paragraphId }) => !hidden.has(paragraphId)) : hits,
    marks: provisionalNoteMarks(hits, notes),
  };
}

/** The layout of the body, or null when the old driver has to make it. */
export function* storyLayout(input: StoryInput): LayoutSteps<SemanticLayout | null> {
  const { revision, options, notes } = input;
  const { session } = options;
  if (options.comparedDriver) return null;
  const refuse = (feature: LegacyFlowFeature): null => {
    countRoute(feature);
    if (session) session.story = null;
    return null;
  };
  const cited = notesOf(input);
  const [blocks, sections] = visibleBody(input.part, input.blocks, input.sections, options);
  const count = Math.max(1, sections.length);

  const state: StoryState = session?.story ?? {
    flow: new DocumentFlow(),
    sections: [],
    pages: [],
    notes: null,
  };
  // A pass that is dropped leaves its pages to the next one.
  if (session) session.story = state;
  const prepared: DocumentSection[] = [];
  const evenAndOddHeaders =
    options.evenAndOddHeaders ??
    Array.from({ length: count }, (_, at) => furnitureForSection(options, at, count)).some(
      (furniture) => furniture?.evenAndOddHeaders === true
    );
  const { cache } = options;
  const live = options.retainKeys || new Set<string>();
  const nameLive: (() => void)[] = [];

  const context = cited ? sectionEndnoteContext(cited.hits, notes!) : {};
  const geometryIn = (at: number): PageGeometry => {
    const section = sections[at];
    if (count === 1 && options.geometry) return options.geometry;
    if (!section) return DEFAULT_PAGE_GEOMETRY;
    const furniture = furnitureForSection(options, at, count);
    return geometryForLayout(section.properties, { ...options, evenAndOddHeaders }, furniture);
  };
  const marksJoinBreak = sectionMarksJoiningBreakSheet(
    sections,
    blocks,
    (at) =>
      sections[at]!.properties.breakType === 'continuous' &&
      samePageSize(geometryIn(at - 1), geometryIn(at))
  );
  for (let at = 0; at < count; at += 1) {
    const section = sections[at];
    const properties = section?.properties ?? DEFAULT_SECTION_PROPERTIES;
    const furniture =
      furnitureForSection(options, at, count) ?? (count === 1 ? options.furniture : undefined);
    const geometry = geometryIn(at);
    const bodies = section ? blocks.slice(section.blockStart, section.blockEndExclusive) : blocks;
    if (bodies.length === 0 && !emptySectionNeedsBlankPage(properties.breakType)) continue;
    const followsTable = endnotesFollowTable(context, at, bodies);
    const pass = yield* sectionPass(bodies, {
      ...options,
      // The boxes of a body of one section stay where an edit without a pass looks for them.
      session: (state.sections[at] ??= count === 1 && session ? session : createLayoutSession()),
      geometry,
      furniture,
      retainKeys: live,
      noteMarks: cited?.marks,
      pageBottomReserves: undefined,
      sectionColumns: properties.columns,
      paragraphLineUnitPt: sectionLineGridPt(section?.properties),
      ...(properties.pageBorders ? { sectionPageBorders: properties.pageBorders } : {}),
      ...(properties.pageNumbering?.fmt
        ? { bodyPageNumberFormat: properties.pageNumbering.fmt }
        : {}),
      ...(sections[at + 1]?.properties.breakType === 'continuous' || followsTable
        ? { sectionMarkCollapses: true }
        : {}),
    });
    const legacy = legacyFeatureOf(pass.section);
    if (legacy) return refuse(legacy);
    nameLive.push(pass.driver.publishRetainedKeys);
    const { widths } = pass.section.columns;
    prepared.push({
      ...pass.section,
      number: at,
      markJoinsBreak: marksJoinBreak[at] === true,
      endnotesFollowTable: followsTable,
      page: (state.pages[at] = sameSection(state.pages[at], {
        id: `section-${at}`,
        properties,
        geometry,
        ...(furniture ? { furniture } : {}),
        notesRestart: 'continuous',
      })),
      floats:
        pass.section.wrapsFurniture ||
        pass.section.features.wraps > 0 ||
        widths.some((width) => width !== widths[0]),
      prepare: (block, width, unframed) =>
        pass.driver.prepareBlock(
          block.kind === 'table' ? block.table : block.paragraph,
          width,
          unframed
        ),
    });
  }
  state.sections.length = count;
  state.pages.length = count;

  const { flow } = state;
  const finalize = (pages: readonly PageRecord[]): SemanticLayout =>
    relabelListMarkers(
      finalizePageFieldProjection({ revision, pages }),
      options.listItems,
      options.measurer
    );
  flow.follow(documentOf(input, state, prepared, cited, evenAndOddHeaders));
  // A host with a frame to show takes the pages that stand and lets the pass go on after it.
  const { pageAfterView } = options;
  // Its pages are final once they stand. Notes and floats can wait for what comes below them.
  const isPlain = !cited && prepared.every(({ floats }) => !floats);
  let reported = 0;
  while (flow.step()) {
    const { ready, settled } = flow;
    const inTable = isPlain && flow.endsInLongTable;
    // A pause shows the pages twice, which costs as much as filling a few of them.
    const isFar = flow.pageCount - ready >= PAGES_PER_REPORT;
    const afterView = isFar || inTable ? pageAfterView?.() : undefined;
    const isAwaited = !pageAfterView || afterView !== undefined;
    const coversView = afterView !== undefined && ready > afterView;
    const reachesView = inTable && (!pageAfterView || ready === afterView);
    // A report lists every page that stands, so the pages between two of them grow as well.
    const enough = Math.max(coversView || reachesView ? 1 : PAGES_PER_REPORT, reported);
    if (!isAwaited || settled || ready === 0 || flow.filled - reported < enough) {
      yield;
      continue;
    }
    reported = flow.filled;
    yield {
      pages: flow.pages(ready),
      finalize,
      ...(coversView ? { coversView } : {}),
      ...(inTable ? { inTable } : {}),
    };
  }
  const pages = flow.pages();
  // The sweep comes after the pages: before them, the lines of the edit are not in the cache yet.
  const sweeps =
    cache !== undefined && options.retainKeys === undefined && (cache.retentionPassDue?.() ?? true);
  if (options.retainKeys || sweeps) for (const name of nameLive) name();
  if (sweeps) cache.retain(live);
  const layout = finalizePageFieldProjection(
    { revision, pages, ...(options.displayMode ? { displayMode: options.displayMode } : {}) },
    { provisional: options.bodyBlockLimit !== undefined }
  );
  markBodyOnlyPages(layout.pages);
  countRoute('flow');
  if (session) {
    // The old driver must not go on from its own state after the flow laid the story out.
    Object.assign(session, {
      story: state,
      previous: layout,
      multi: null,
      notes: null,
      notePageBottomReserves: null,
      checkpoints: [],
      keys: [],
      context: '',
      stats: {
        placed: flow.made,
        total: flow.blocks,
        reusedPages: flow.kept,
        fullPasses: session.stats.fullPasses + (flow.kept === 0 && flow.filled > 0 ? 1 : 0),
      },
    } satisfies Partial<LayoutSession>);
  }
  return layout;
}

function documentOf(
  { options, notes }: StoryInput,
  state: StoryState,
  sections: readonly DocumentSection[],
  cited: StoryNotes | null,
  evenAndOddHeaders: boolean
): FlowDocument {
  const { styleCascade } = options;
  if (cited && notes) {
    const hits = JSON.stringify([...cited.marks.marks]);
    const known = state.notes;
    if (!known || known.hits !== hits || !sameInput(known.input, notes))
      state.notes = { input: notes, hits, stories: new NoteStories(notes, cited.marks) };
  } else state.notes = null;
  return {
    sections,
    rules: {
      compatibilityMode: options.compatibilityMode,
      spacesAddUp: styleCascade?.fixedParagraphSpacing === true,
      markFollowsPageBreak: styleCascade?.pageBreakMarkOnNextPage === true,
    },
    facingPages: documentHasFacingPages(options.pageMarginSettings, evenAndOddHeaders),
    noColumnBalance: styleCascade?.noColumnBalance === true,
    notes: state.notes && {
      stories: state.notes.stories,
      runs: endNoteRuns(
        cited!.hits,
        notes!,
        new Map(sections.map(({ number, page }) => [number, page.id]))
      ),
      onPage: PageNoteMarks.of(cited!.hits, notes!),
    },
    running: options.showFieldCodes
      ? null
      : RunningHeaders.of(
          sections.map(({ page }) => page.furniture),
          styleCascade,
          options
        ),
  };
}
