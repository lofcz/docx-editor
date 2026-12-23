// A commit of the body as published pages, through the page flow alone.
//
// The story is prepared section by section and filled in one page tree. A story with something
// that the filler does not place yet goes to the old driver as a whole (`legacy-routes.ts`).

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { finalizePageFieldProjection } from '../field-projection.ts';
import { carryLayoutReadCaches } from '../layout-read-caches.ts';
import { createLayoutSession, type LayoutSession } from '../layout-session.ts';
import type { LayoutSteps } from '../layout-steps.ts';
import { furnitureForSection } from '../multi-section-layout.ts';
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
import { emptySectionNeedsBlankPage } from '../multi-section-layout.ts';
import {
  endnotePropsFor,
  endnotesFollowTable,
  sectionEndnoteContext,
} from '../section-endnotes.ts';
import { sectionMarksJoiningBreakSheet } from '../section-mark-break.ts';
import { sectionPass } from '../section-pass.ts';
import {
  DEFAULT_SECTION_PROPERTIES,
  sectionLineGridPt,
  type DocumentSection as SectionOfPart,
} from '../section-properties.ts';
import type { SemanticLayoutOptions } from '../semantic-layout-options.ts';
import { DEFAULT_PAGE_GEOMETRY, type PageGeometry, type SemanticLayout } from '../semantic-records.ts';
import { DocumentFlow, type DocumentSection, type FlowDocument } from './document-flow.ts';
import { endNoteRunId, type EndNoteRun } from './end-notes.ts';
import { countRoute } from './flow-section.ts';
import type { LegacyFlowFeature } from './legacy-routes.ts';
import { NoteStories } from './note-stories.ts';
import { PageNoteMarks } from './page-note-marks.ts';
import { RunningHeaders } from './running-headers.ts';
import type { RoutedSection } from './section-route.ts';

/** What a session keeps of the story between two commits. */
export interface StoryState {
  readonly flow: DocumentFlow;
  readonly sections: LayoutSession[];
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
function legacyFeatureOf({ options, features, wrapsFurniture }: RoutedSection) {
  if (features.floatingTables > 0) return 'positioned-tables';
  if (features.frames > 0 || options.disabledParagraphFrameIds?.size) return 'frames';
  if (wrapsFurniture) return 'anchored-drawings';
  return null;
}

const sameInput = (left: NotesLayoutInput, right: NotesLayoutInput): boolean => {
  const [before, after] = [Object.entries(left), right as unknown as Record<string, unknown>];
  return (
    before.length === Object.keys(right).length &&
    before.every(([key, value]) => typeof value === 'function' || Object.is(value, after[key]))
  );
};

/** Endnotes in the order of their references, where their section puts them. */
function endNoteRuns(
  hits: readonly PageRefHit[],
  input: NotesLayoutInput,
  sections: readonly DocumentSection[]
): readonly EndNoteRun[] {
  const last = sections[sections.length - 1]!;
  const scopes = new Map<string, EndNoteRun & { readonly scopes: string[] }>();
  for (const { noteKind, noteId, sectionIndex } of hits) {
    if (noteKind !== 'endnote') continue;
    const placement = endnotePropsFor(input, sectionIndex).pos === 'sectEnd' ? 'sectEnd' : 'docEnd';
    const own = sections.find(({ number }) => number === sectionIndex) ?? last;
    const after = (placement === 'sectEnd' ? own : last).page.id;
    const id = endNoteRunId(after, placement);
    let run = scopes.get(id);
    if (!run) scopes.set(id, (run = { id, after, placement, scopes: [] }));
    const scope = `endnote:${noteId}`;
    if (!run.scopes.includes(scope)) run.scopes.push(scope);
  }
  return [...scopes.values()].sort(
    (left, right) => Number(left.placement === 'docEnd') - Number(right.placement === 'docEnd')
  );
}

interface StoryNotes {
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
  return { hits, marks: provisionalNoteMarks(hits, notes) };
}

const collectsFootnotes = ({ pos }: NotesLayoutInput['documentFootnoteProps']): boolean =>
  pos === 'sectEnd' || pos === 'docEnd';

/** The layout of the body, or null when the old driver has to make it. */
export function* storyLayout(input: StoryInput): LayoutSteps<SemanticLayout | null> {
  const { blocks, sections, revision, options, notes } = input;
  const { session } = options;
  if (options.comparedDriver) return null;
  const refuse = (feature: LegacyFlowFeature): null => {
    countRoute(feature);
    if (session) session.story = null;
    return null;
  };
  const count = Math.max(1, sections.length);
  const cited = notesOf(input);
  if (cited && [notes!.documentFootnoteProps, ...notes!.footnotePropsBySection].some(collectsFootnotes))
    return refuse('endnotes');

  const state: StoryState = session?.story ?? { flow: new DocumentFlow(), sections: [], notes: null };
  const prepared: DocumentSection[] = [];
  const evenAndOddHeaders =
    options.evenAndOddHeaders ??
    Array.from({ length: count }, (_, at) => furnitureForSection(options, at, count)).some(
      (furniture) => furniture?.evenAndOddHeaders === true
    );
  const { cache } = options;
  const sweeps = cache !== undefined && options.retainKeys !== false;
  const retained =
    options.retainKeys ||
    (sweeps && (cache.retentionPassDue?.() ?? true) ? new Set<string>() : false);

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
    if (bodies.length === 0) {
      if (emptySectionNeedsBlankPage(properties.breakType)) return refuse('sections');
      continue;
    }
    const followsTable = endnotesFollowTable(context, at, bodies);
    const pass = yield* sectionPass(bodies, revision, {
      ...options,
      // The boxes of a body of one section stay where an edit without a pass looks for them.
      session: (state.sections[at] ??= count === 1 && session ? session : createLayoutSession()),
      geometry,
      furniture,
      retainKeys: retained,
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
    const legacy = legacyFeatureOf(pass.section.routed);
    if (legacy) return refuse(legacy);
    pass.driver.publishRetainedKeys();
    const { widths } = pass.section.columns;
    prepared.push({
      ...pass.section,
      number: at,
      markJoinsBreak: marksJoinBreak[at] === true,
      endnotesFollowTable: followsTable,
      page: {
        id: `section-${at}`,
        properties,
        geometry,
        ...(furniture ? { furniture } : {}),
        notesRestart: 'continuous',
      },
      floats: pass.section.routed.features.wraps > 0 || widths.some((width) => width !== widths[0]),
      prepare: ({ ...block }, width) =>
        pass.driver.prepareBlock(block.kind === 'table' ? block.table : block.paragraph, width),
    });
  }
  if (retained && !options.retainKeys) cache!.retain(retained);
  state.sections.length = count;

  const { flow } = state;
  flow.follow(documentOf(input, state, prepared, cited, evenAndOddHeaders));
  while (flow.step()) yield;
  const pages = flow.pages();
  const layout = finalizePageFieldProjection(
    { revision, pages, ...(options.displayMode ? { displayMode: options.displayMode } : {}) },
    { provisional: options.bodyBlockLimit !== undefined }
  );
  markBodyOnlyPages(layout.pages);
  countRoute('flow');
  if (session) {
    if (session.previous) carryLayoutReadCaches(session.previous, layout);
    // The old driver must not go on from its own state after the flow laid the story out.
    Object.assign(session, {
      story: state,
      previous: layout,
      multi: null,
      flow: null,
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
        sections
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
