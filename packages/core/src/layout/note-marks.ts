// The marks of notes, from the references of the document and the numbering rules of its sections.

import type { NoteKind } from '../store/package/note-nodes.ts';
import type {
  ResolvedEndnoteProperties,
  ResolvedFootnoteProperties,
} from '../store/package/note-properties.ts';
import { MAX_NOTES_LAID_OUT } from './note-layout.ts';
import type { NotesLayoutInput } from './note-layout-input.ts';
import { deriveNoteDisplayMarksResolved, type NoteReferenceSite } from './note-numbering.ts';
import { noteMarkKey, type NoteMarkContext } from './note-projection.ts';
import type { PageRefHit } from './note-ref-hit.ts';
import { formatNumFmt } from './numbering-format.ts';
import { DEFAULT_RUN_STYLE, resolveRunStyle, type ResolvedRunStyle } from './run-style.ts';
import { endnotePropsFor } from './section-endnotes.ts';
import { cascadeRunProperties, type StyleCascadeTable } from './style-cascade.ts';

/**
 * Cap on synthetic eachPage mark candidates measured per section (plus actual marks).
 *
 * eachPage sequences restart every page, so a page almost never carries more than a
 * handful of auto-numbered notes. Measuring `numStart .. numStart + N - 1` covers
 * single→double digit decimal growth and typical roman width peaks (e.g. `viii` vs `ix`)
 * without scanning hostile `numStart` ranges unboundedly. Derived marks already assigned
 * for the pass are always included in addition to this window.
 */
export const MAX_EACH_PAGE_MARK_CANDIDATES = 12;

/** Scan an OOXML part's laid-out paragraph ids → refs already collected from the package. */
export function buildPageRefHits(
  refs: readonly {
    readonly noteKind: NoteKind;
    readonly noteId: number;
    readonly nodeId?: string;
    readonly paragraphId: string;
    readonly atomOffset: number;
    readonly customMarkFollows: boolean;
  }[],
  paragraphSectionIndex: ReadonlyMap<string, number>
): readonly PageRefHit[] {
  const hits: PageRefHit[] = [];
  for (const ref of refs) {
    if (hits.length >= MAX_NOTES_LAID_OUT) break;
    hits.push({
      ...ref,
      sectionIndex: paragraphSectionIndex.get(ref.paragraphId) ?? 0,
    });
  }
  return hits;
}

export function footnotePropsFor(
  input: NotesLayoutInput,
  sectionIndex: number
): ResolvedFootnoteProperties {
  return (
    input.footnotePropsBySection[sectionIndex] ??
    input.footnotePropsBySection[0] ??
    input.documentFootnoteProps
  );
}

function effectiveNoteMarkStyle(
  noteKind: NoteKind,
  styleCascade: StyleCascadeTable | undefined
): ResolvedRunStyle {
  const styleId = noteKind === 'footnote' ? 'FootnoteReference' : 'EndnoteReference';
  if (!styleCascade) {
    return { ...DEFAULT_RUN_STYLE, verticalAlign: 'superscript' };
  }
  const props = cascadeRunProperties(
    [],
    [{ localName: 'rStyle', attributes: { val: styleId } }],
    styleCascade
  );
  return resolveRunStyle(props, styleCascade.themeFonts);
}

/**
 * Pick the widest-measuring eachPage reservation string across actual marks and a bounded
 * window of per-section candidate values/formats. Selection is by measured width under the
 * effective mark style — not string length — so proportional fonts where a shorter glyph
 * run is wider (e.g. `ii` vs `10`) reserve correctly.
 */
function selectEachPageReservedMarkText(
  marks: ReadonlyMap<string, string | null>,
  input: NotesLayoutInput,
  footnoteSites: readonly NoteReferenceSite[],
  endnoteSites: readonly NoteReferenceSite[]
): string | undefined {
  // ECMA-376 Part 1 §17.11.19, w:numRestart (CT_NumRestart, ST_RestartNumber
  // §17.18.74). A page can contain at most the automatic references seen so far
  // for that kind, even if it spans sections. Count w:footnoteReference and
  // w:endnoteReference (CT_FtnEdnRef, §§17.11.14, 17.11.7) separately.
  const limits = new Map<ResolvedFootnoteProperties | ResolvedEndnoteProperties, number>();
  const collect = (
    sites: readonly NoteReferenceSite[],
    properties: typeof footnotePropsFor | typeof endnotePropsFor
  ) => {
    let count = 0;
    for (const site of sites) {
      if (site.customMarkFollows) continue;
      count = Math.min(count + 1, MAX_EACH_PAGE_MARK_CANDIDATES);
      const props = properties(input, site.sectionIndex);
      if (props.numRestart === 'eachPage') limits.set(props, count);
    }
  };
  collect(footnoteSites, footnotePropsFor);
  collect(endnoteSites, endnotePropsFor);
  if (!limits.size) return undefined;

  // Format the reachable window from w:numStart (CT_DecimalNumber, §17.11.20)
  // using w:numFmt (CT_NumFmt, §§17.11.17–17.11.18). Keep actual marks beyond it.
  const candidates = new Set<string>();
  for (const mark of marks.values()) if (mark) candidates.add(mark);
  for (const [props, limit] of limits) {
    for (let i = 0; i < limit; i++) {
      const text = formatNumFmt(props.numFmt, props.numStart + i, props.format);
      if (text) candidates.add(text);
    }
  }

  const style = effectiveNoteMarkStyle('footnote', input.styleCascade);
  let best: string | undefined;
  let bestWidth = -1;
  for (const text of candidates) {
    const width = input.measurer.measure(text, style);
    if (
      width > bestWidth + 0.001 ||
      (Math.abs(width - bestWidth) <= 0.001 && text.length > (best?.length ?? 0))
    ) {
      best = text;
      bestWidth = width;
    }
  }
  return best;
}

type MarkedSite = NoteReferenceSite & Pick<PageRefHit, 'nodeId'>;

export function buildMarkContext(
  footnoteSites: readonly MarkedSite[],
  endnoteSites: readonly MarkedSite[],
  input: NotesLayoutInput
): NoteMarkContext {
  const fnMarks = deriveNoteDisplayMarksResolved('footnote', footnoteSites, (sectionIndex) =>
    footnotePropsFor(input, sectionIndex)
  );
  const enMarks = deriveNoteDisplayMarksResolved('endnote', endnoteSites, (sectionIndex) =>
    endnotePropsFor(input, sectionIndex)
  );
  const marks = new Map<string, string | null>();
  const repeats = new Map<string, string | null>();
  const add = (
    kind: NoteKind,
    sites: readonly MarkedSite[],
    entries: ReturnType<typeof deriveNoteDisplayMarksResolved>
  ): void => {
    for (const [at, { noteId, mark }] of entries.entries()) {
      const key = noteMarkKey(kind, noteId);
      const { nodeId } = sites[at]!;
      if (!marks.has(key)) marks.set(key, mark);
      else if (nodeId) repeats.set(nodeId, mark);
    }
  };
  add('footnote', footnoteSites, fnMarks);
  add('endnote', endnoteSites, enMarks);

  const reservedMarkText = selectEachPageReservedMarkText(
    marks,
    input,
    footnoteSites,
    endnoteSites
  );
  return {
    marks,
    ...(repeats.size > 0 ? { repeats } : {}),
    ...(reservedMarkText ? { reservedMarkText } : {}),
  };
}

/**
 * Build a continuous (pre-page) mark context for the first body layout pass.
 * eachPage reserves digit width; `note-mark-projection.ts` puts final marks
 * onto body citations after page assignment.
 */
export function provisionalNoteMarks(
  refs: readonly PageRefHit[],
  input: NotesLayoutInput
): NoteMarkContext {
  const footnoteSites: MarkedSite[] = [];
  const endnoteSites: MarkedSite[] = [];
  for (const ref of refs) {
    const site: MarkedSite = {
      noteId: ref.noteId,
      ...(ref.nodeId ? { nodeId: ref.nodeId } : {}),
      sectionIndex: ref.sectionIndex,
      customMarkFollows: ref.customMarkFollows,
    };
    if (ref.noteKind === 'footnote') footnoteSites.push(site);
    else endnoteSites.push(site);
  }
  return buildMarkContext(footnoteSites, endnoteSites, input);
}
