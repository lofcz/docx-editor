// A commit of the body as published pages, through the page flow alone.
//
// The story is prepared section by section and filled in one page tree.

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { changedRun, joinRuns, noteRun } from '../block-run.ts';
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
import { DEFAULT_REVISION_DISPLAY_MODE } from '../revision-projection.ts';
import { samePageSize } from '../continuous-section-sheet.ts';
import { endnotesFollowTable, sectionEndnoteContext } from '../section-endnotes.ts';
import { sectionMarksJoiningBreakSheet } from '../section-mark-break.ts';
import { sectionPass } from '../section-pass.ts';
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
import {
  DocumentFlow,
  type DocumentRuns,
  type DocumentSection,
  type FlowDocument,
} from './document-flow.ts';
import { endNoteRuns } from './end-notes.ts';
import { NoteStories } from './note-stories.ts';
import { sameSection, type PageSection } from './page-environment.ts';
import { PageNoteMarks } from './page-note-marks.ts';
import { RunningHeaders } from './running-headers.ts';
import { sameMarks, sameNotesInput, sameReferences } from './same-notes.ts';

/**
 * Pages that are filled before the first report to a host that names no page of its view; each
 * later one waits for twice as many. With fewer pages than this left, nobody is told of the view.
 */
const PAGES_PER_REPORT = 8;

/** The pages of an earlier version. */
interface EarlierPages {
  readonly flow: DocumentFlow;
  /** Where its blocks are not those of the last pass. Null: every block has to be compared. */
  readonly runs: DocumentRuns | null;
}

/** The blocks `[from, to)` of the body, as the list of a section. */
interface SectionBodies {
  readonly from: number;
  readonly to: number;
  readonly list: readonly OoxmlElement[];
}

/** What a session keeps of the story between two commits. */
export interface StoryState {
  flow: DocumentFlow;
  /** The pages before the last edit that filled more than one, for the way back. */
  earlier: EarlierPages | null;
  /** The blocks of the last pass, and those of its sections. */
  bodies: { readonly blocks: readonly OoxmlElement[]; readonly of: readonly SectionBodies[] } | null;
  /** The document of the last pass. */
  part: OoxmlPart | null;
  readonly sections: LayoutSession[];
  /** What the pages have from each section, by its number. */
  readonly pages: PageSection[];
  notes: KnownNotes | null;
}

export interface StoryInput {
  readonly part: OoxmlPart;
  readonly revision: number;
  readonly blocks: readonly OoxmlElement[];
  readonly sections: readonly SectionOfPart[];
  readonly options: SemanticLayoutOptions;
  readonly notes: NotesLayoutInput | undefined;
}

interface StoryNotes {
  /** References that stand on a page: those in folded content controls do not. */
  readonly hits: readonly PageRefHit[];
  /** All of them. The marks follow from these and from the rules of `NotesLayoutInput`. */
  readonly references: readonly PageRefHit[];
  readonly marks: NoteMarkContext;
}

interface KnownNotes extends Pick<StoryNotes, 'references' | 'marks'> {
  readonly input: NotesLayoutInput;
  readonly stories: NoteStories;
}

/** `known`: the notes of the last pass. Marks that say the same stay the same object. */
function notesOf(
  { part, sections, options, notes }: StoryInput,
  known: KnownNotes | null | undefined
): StoryNotes | null {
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
    references: hits,
    marks: marksOf(hits, notes, known),
  };
}

function marksOf(
  references: readonly PageRefHit[],
  notes: NotesLayoutInput,
  known: KnownNotes | null | undefined
): NoteMarkContext {
  if (!known || !sameNotesInput(known.input, notes)) return provisionalNoteMarks(references, notes);
  if (sameReferences(known.references, references)) return known.marks;
  const marks = provisionalNoteMarks(references, notes);
  return sameMarks(known.marks, marks) ? known.marks : marks;
}

/**
 * Go on to the pages of `document`. An undo of a large paste brings back the paragraphs of the
 * version before it, and so do a redo and a paste that is deleted: such a version goes on from the
 * pages that it had. Answers the pages before an edit that goes on from the last version.
 */
function follow(state: StoryState, part: OoxmlPart, document: FlowDocument): EarlierPages | null {
  const { flow: last, earlier } = state;
  const runs = last.changesTo(document);
  // A document can have more than one pass: with other fonts, or with more of its list numbers.
  const change = state.part === part ? 0 : lengthOf(runs);
  state.part = part;
  if (earlier) {
    const within = earlier.runs && runs && earlier.runs.map((run, at) => joinRuns(run, runs[at]!));
    const back = earlier.flow.changesTo(document, within);
    if (change > 0 && lengthOf(back) < change) {
      state.flow = earlier.flow;
      state.earlier = { flow: last, runs };
      state.flow.takeOver(last);
      state.flow.follow(document);
      return null;
    }
    state.earlier = { flow: earlier.flow, runs: back };
  }
  const before = change > 0 ? { flow: last.copy(), runs } : null;
  last.follow(document);
  return before;
}

const lengthOf = (runs: DocumentRuns | null): number =>
  runs?.reduce((sum, { from, before, after }) => sum + Math.max(before, after) - from, 0) ??
  Infinity;

/** The blocks of each section. A section that an edit leaves alone keeps its list. */
function bodiesOf(
  state: StoryState,
  blocks: readonly OoxmlElement[],
  sections: readonly SectionOfPart[]
): readonly SectionBodies[] {
  const last = state.bodies;
  const run = last && changedRun(last.blocks, blocks);
  const of = sections.map(({ blockStart: from, blockEndExclusive: to }, at): SectionBodies => {
    if (from === 0 && to === blocks.length) return { from, to, list: blocks };
    const known = last?.of[at];
    if (!run || !known) return { from, to, list: blocks.slice(from, to) };
    const moved = run.after - run.before;
    const [isAbove, isBelow] = [to <= run.from, from >= run.after];
    // The place of these blocks in the last pass.
    const stood = known.from === (isBelow ? from - moved : from);
    const ended = known.to === (isAbove ? to : to - moved);
    if (stood && ended && (isAbove || isBelow)) return { from, to, list: known.list };
    const list = blocks.slice(from, to);
    if (stood && ended && from <= run.from && run.after <= to)
      noteRun(known.list, list, {
        from: run.from - from,
        before: run.before - from,
        after: run.after - from,
      });
    return { from, to, list };
  });
  state.bodies = { blocks, of };
  return of;
}

/** The layout of the body. */
export function* storyLayout(input: StoryInput): LayoutSteps<SemanticLayout> {
  const { revision, options, notes } = input;
  const { session } = options;
  const cited = notesOf(input, session?.story?.notes);
  const [blocks, sections] = visibleBody(input.part, input.blocks, input.sections, options);
  const count = Math.max(1, sections.length);

  const state: StoryState = session?.story ?? {
    flow: new DocumentFlow(),
    earlier: null,
    bodies: null,
    part: null,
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
  const bodiesIn = bodiesOf(state, blocks, sections);
  for (let at = 0; at < count; at += 1) {
    const section = sections[at];
    const properties = section?.properties ?? DEFAULT_SECTION_PROPERTIES;
    const furniture =
      furnitureForSection(options, at, count) ?? (count === 1 ? options.furniture : undefined);
    const geometry = geometryIn(at);
    const bodies = bodiesIn[at]?.list ?? blocks;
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
      sectionColumns: properties.columns,
      opensDocument: bodies[0] === blocks[0],
      paragraphLineUnitPt: sectionLineGridPt(section?.properties),
      ...(properties.pageNumbering?.fmt
        ? { bodyPageNumberFormat: properties.pageNumbering.fmt }
        : {}),
      ...(sections[at + 1]?.properties.breakType === 'continuous' || followsTable
        ? { sectionMarkCollapses: true }
        : {}),
    });
    nameLive.push(pass.publishRetainedKeys);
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
        pass.section.features.floatingTables > 0 ||
        widths.some((width) => width !== widths[0]),
      prepare: (block, width, unframed) =>
        pass.prepareBlock(block.kind === 'table' ? block.table : block.paragraph, width, unframed),
    });
  }
  state.sections.length = count;
  state.pages.length = count;

  /** Pages after `completed` are those of the last layout, and keep its numbers until they stand. */
  const finalize = (pages: readonly PageRecord[], completed: number): SemanticLayout =>
    relabelListMarkers(
      finalizePageFieldProjection({ revision, pages }),
      options.listItems,
      options.measurer,
      completed
    );
  const document = documentOf(input, state, prepared, cited, evenAndOddHeaders);
  const before = follow(state, input.part, document);
  const { flow } = state;
  // A host with a frame to show takes the pages that stand and lets the pass go on after it.
  const { pageAfterView } = options;
  // Its pages are final once they stand. Notes and floats can wait for what comes below them.
  const isPlain = !cited && prepared.every(({ floats }) => !floats);
  // The first pass of an opening shows its pages as soon as they fill the view.
  const opening = options.bodyBlockLimit !== undefined && !session?.previous;
  let reported = 0;
  // An edit can leave the pages near the view as they stand. They show before the first step.
  for (let stood = true; stood || flow.step(); stood = false) {
    if (before && flow.filled === 2) state.earlier = before;
    const { ready, settled } = flow;
    if (stood && (settled || ready === 0)) continue;
    const inTable = isPlain && flow.endsInLongTable;
    // A pause shows the pages twice, which costs as much as filling a few of them.
    const { open } = flow;
    const isFar = open >= PAGES_PER_REPORT;
    const afterView = isFar || inTable ? pageAfterView?.() : undefined;
    const isAwaited = !pageAfterView || afterView !== undefined;
    const coversView = afterView !== undefined && ready > afterView;
    const reachesView = inTable && (!pageAfterView || ready === afterView);
    // A report lists every page that stands, so the pages between two of them grow as well.
    const enough = Math.max(coversView || reachesView ? 1 : PAGES_PER_REPORT, reported);
    const isDue = stood ? coversView || reachesView : opening || flow.filled - reported >= enough;
    if (!isAwaited || settled || ready === 0 || !isDue) {
      if (!stood) yield;
      continue;
    }
    reported = flow.filled;
    yield {
      pages: flow.pages(ready),
      finalize: (pages) => finalize(pages, ready),
      open,
      ...(coversView ? { coversView } : {}),
      ...(inTable ? { inTable } : {}),
      ...(opening ? { opening } : {}),
    };
  }
  const pages = flow.pages();
  // The sweep comes after the pages: before them, the lines of the edit are not in the cache yet.
  const sweeps =
    cache !== undefined && options.retainKeys === undefined && (cache.retentionPassDue?.() ?? true);
  if (options.retainKeys || sweeps) {
    for (const name of nameLive) name();
    for (const key of flow.cellBreakKeys()) live.add(key);
  }
  if (sweeps) cache.retain(live);
  const layout = finalizePageFieldProjection(
    { revision, pages, ...(options.displayMode ? { displayMode: options.displayMode } : {}) },
    { provisional: options.bodyBlockLimit !== undefined }
  );
  if (session) {
    Object.assign(session, {
      story: state,
      previous: layout,
      stats: {
        placed: flow.made,
        total: flow.blocks,
        reusedPages: flow.kept,
        // A pass that paused has listed its own pages before. Without a last layout it kept none.
        fullPasses:
          session.stats.fullPasses +
          ((!session.previous || flow.kept === 0) && flow.filled > 0 ? 1 : 0),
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
    const { references, marks } = cited;
    state.notes =
      state.notes?.marks === marks
        ? { ...state.notes, references }
        : { input: notes, references, marks, stories: new NoteStories(notes, marks) };
  } else state.notes = null;
  return {
    sections,
    rules: {
      compatibilityMode: options.compatibilityMode,
      spacesAddUp: styleCascade?.fixedParagraphSpacing === true,
      markFollowsPageBreak: styleCascade?.pageBreakMarkOnNextPage === true,
      ...(options.onPageFault ? { onFault: options.onPageFault } : {}),
    },
    facingPages: documentHasFacingPages(options.pageMarginSettings, evenAndOddHeaders),
    noColumnBalance: styleCascade?.noColumnBalance === true,
    notes: state.notes && {
      stories: state.notes.stories,
      runs: endNoteRuns(
        cited!.hits,
        notes!,
        cited!.marks,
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
