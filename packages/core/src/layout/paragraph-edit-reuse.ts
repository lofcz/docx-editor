// Line breaks after a small edit in a long paragraph.
//
// A w:p (CT_P, ECMA-376 Part 1 §17.3.1.22) breaks into lines one after another,
// each from where the last one ended. For simple text, an edit to its runs
// (w:r, CT_R, §17.3.2.25) or their text (w:t, CT_Text, §17.3.3.31) cannot move
// a line when the word after it ended before the first changed character. Keep
// those lines of the previous revision, and break the rest from the start of the
// first line that is not kept. Below the edit, a line that starts where a line of
// the same text started goes on in the same way, so the break ends there and the
// old lines follow, with their offsets moved.
//
// Some text selects rules for the whole paragraph. One East Asian character,
// for example, can move a line far before it. So this applies only when every
// character and run property of the paragraph is in a small set without such
// rules. Anything else breaks the whole paragraph.

import type { OoxmlProperty } from '@docx-editor.dev/core/store';
import type { OoxmlElement, OoxmlNode } from '../store/package/ooxml-tree.ts';
import { sameOrderedChildren } from '../store/package/same-ordered-children.ts';
import { modelTextOfRunChild } from './field-run-text.ts';
import { paragraphHyphenation } from './hyphenation/automatic-hyphen-break.ts';
import {
  copyLineHangingPunctuation,
  lineHangingPunctuationAdvance,
} from './line-hanging-punctuation.ts';
import type { ParagraphBreakRequest } from './paragraph-break-request.ts';
import { frozenLine, type PendingLine } from './pending-line.ts';
import { paragraphMergeGroupOf } from './story-roots.ts';
import { styleSeparatorMembersOf } from './style-separator-group.ts';
import { paragraphIsRtl } from './rtl-paragraph.ts';
import { editableTableParagraph, ordinaryBreakParagraph } from './table-ordinary-paragraph.ts';

type Request = Omit<ParagraphBreakRequest, 'cache' | 'cacheKey'>;

// A line ends where the next word does not fit, and the last word of a paragraph can
// have rules of its own. So the text after a kept line has a whole word and the start of
// another one before the edit.
const WORD_AND_NEXT = /[^ ] +[^ ]/;

let observed: { kept: number; broken: number } | null = null;

/** @internal Counts lines kept from the previous revision and lines broken again. */
export function editedParagraphTestRecorder(): {
  readonly kept: number;
  readonly broken: number;
  dispose(): void;
} {
  const counts = { kept: 0, broken: 0 };
  const prior = observed;
  observed = counts;
  return {
    get kept() {
      return counts.kept;
    },
    get broken() {
      return counts.broken;
    },
    dispose() {
      if (observed === counts) observed = prior;
    },
  };
}

// w:rtl (CT_OnOff, §17.3.2.30), w:cs (CT_OnOff, §17.3.2.7), w:eastAsianLayout
// (CT_EastAsianLayout, §17.3.2.10), w:fitText (CT_FitText, §17.3.2.14),
// w:em (CT_Em, §17.3.2.12), and a w:rFonts hint (CT_Fonts, §17.3.2.26).
const COMPLEX_RUN_PROPERTIES = new Set(['rtl', 'cs', 'eastAsianLayout', 'fitText', 'em']);
function complexRunProperty(property: OoxmlProperty): boolean {
  return (
    COMPLEX_RUN_PROPERTIES.has(property.localName) ||
    (property.localName === 'rFonts' && property.attributes?.hint !== undefined)
  );
}

/** Whether a line can only move the lines after it, for the inputs other than the content. */
function breaksLineByLine({ flow, formatting, styleCascade }: Request): boolean {
  if (
    flow.startOffset ||
    flow.pageExclusionZones?.length ||
    flow.fieldCodeRanges?.length ||
    flow.tocLinkStyleRanges?.length ||
    flow.suppressEmptyPlaceholderLine ||
    flow.advanceShifts ||
    flow.anchorCellBox ||
    flow.ownBandsFromFirstLine?.size
  )
    return false;
  // Automatic hyphenation (w:autoHyphenation, CT_OnOff, ECMA-376 Part 1
  // §17.15.1.10) counts consecutive hyphenated lines across the whole
  // paragraph (w:consecutiveHyphenLimit, CT_DecimalNumber, §17.15.1.22).
  if (paragraphHyphenation(styleCascade, formatting.props)) return false;
  // A right-to-left paragraph (w:bidi, CT_OnOff, §17.3.1.6) reorders each line.
  // Inherited complex script, East Asian or fitted text runs refuse too.
  return !(
    paragraphIsRtl(formatting.props) ||
    formatting.inheritedRunProperties.some(complexRunProperty) ||
    formatting.markRunProperties.some(complexRunProperty)
  );
}

// Run properties (w:rPr, CT_RPr, ECMA-376 Part 1 §17.3.2.28) that change
// only the width, height or paint of their own text. Fonts (w:rFonts,
// CT_Fonts, §17.3.2.26), languages (w:lang, CT_Language, §17.3.2.20) and
// styles (w:rStyle, CT_String, §17.3.2.29) can select East Asian or complex
// script rules, so they refuse.
const SIMPLE_RUN_PROPERTIES = new Set([
  'b',
  'bCs',
  'i',
  'iCs',
  'u',
  'sz',
  'szCs',
  'color',
  'strike',
  'dstrike',
  'caps',
  'smallCaps',
  'highlight',
  'shd',
  'noProof',
  'spacing',
  'vertAlign',
  'position',
  'kern',
]);

/**
 * Characters with no rule that reads beyond the nearest break: Latin,
 * Greek and Cyrillic letters, ASCII marks and common quotes and dashes.
 * East Asian, complex script and right-to-left text select rules for the
 * whole paragraph. Combining marks, no-break spaces and hyphens join
 * neighbours, and optional hyphens (U+00AD) break inside words.
 */
const SIMPLE_TEXT =
  // U+0387 (ano teleia) is punctuation between the Greek letters and refuses.
  /^[\u0020-\u007e\u00c0-\u024f\u0386\u0388-\u03ce\u0400-\u045f\u2013\u2014\u2018\u2019\u201c\u201d]*$/;

const simpleTexts = new WeakMap<object, boolean>();
const simpleParagraphs = new WeakMap<object, boolean>();

function simpleTextNode(node: OoxmlElement): boolean {
  let known = simpleTexts.get(node);
  if (known === undefined) {
    known = true;
    for (const value of node.children) {
      if (value.kind !== 'textValue') {
        known = false;
        break;
      }
      known = SIMPLE_TEXT.test(value.value);
      if (!known) break;
    }
    simpleTexts.set(node, known);
  }
  return known;
}

function simpleRunChild(node: OoxmlNode): boolean {
  if (node.kind === 'textValue') return false;
  if (node.kind === 'text' || node.kind === 'deletedText') return simpleTextNode(node);
  if (node.kind === 'tab') return node.children.length === 0;
  if (node.kind === 'runProperties')
    return node.children.every(
      (property) => property.children.length === 0 && SIMPLE_RUN_PROPERTIES.has(property.localName)
    );
  // A text wrapping w:br (CT_Br, §17.3.3.1) ends a line. Page and column
  // breaks also move the following text.
  if (node.kind === 'hardBreak')
    return node.attributes.every((a) => a.localName === 'type' && a.value === 'textWrapping');
  return node.localName === 'lastRenderedPageBreak' && node.children.length === 0;
}

function simpleRun(node: OoxmlNode): boolean {
  return node.kind === 'run' && node.children.every(simpleRunChild);
}

// w:ins (CT_RunTrackChange, §17.13.5.18) and w:del (CT_RunTrackChange,
// §17.13.5.14) around runs.
function isRevision(node: OoxmlNode): boolean {
  return node.kind === 'revisionInsert' || node.kind === 'revisionDelete';
}

/** Every run of the paragraph has simple properties and characters only. */
function simpleParagraph(paragraph: OoxmlElement): boolean {
  let known = simpleParagraphs.get(paragraph);
  if (known === undefined) {
    known = paragraph.children.every(
      (child) =>
        child.kind === 'paragraphProperties' ||
        (child.kind !== 'textValue' && child.localName === 'proofErr') ||
        simpleRun(child) ||
        (child.kind !== 'textValue' && isRevision(child) && child.children.every(simpleRun))
    );
    simpleParagraphs.set(paragraph, known);
  }
  return known;
}

/** Model length of a run child, a run, or a paragraph child (§17.3.1.22). */
function modelLength(node: OoxmlNode): number {
  if (node.kind !== 'textValue' && isRevision(node)) {
    let length = 0;
    for (const child of node.children) length += modelLength(child);
    return length;
  }
  if (node.kind === 'run') {
    let length = 0;
    for (const child of node.children) length += modelTextOfRunChild(child).length;
    return length;
  }
  return node.kind === 'textValue' ? node.value.length : modelTextOfRunChild(node).length;
}

function sameNode(a: OoxmlNode, b: OoxmlNode): boolean {
  if (a === b) return true;
  if (a.kind === 'textValue' || b.kind === 'textValue') return false;
  return (
    a.kind === b.kind &&
    a.namespaceUri === b.namespaceUri &&
    a.localName === b.localName &&
    a.attributes.length === b.attributes.length &&
    a.attributes.every(
      (attribute, i) =>
        attribute.localName === b.attributes[i]!.localName &&
        attribute.namespaceUri === b.attributes[i]!.namespaceUri &&
        attribute.value === b.attributes[i]!.value
    ) &&
    sameOrderedChildren(a, b)
  );
}

function textOf(node: OoxmlNode): string | undefined {
  if (node.kind !== 'text' || node.children.length !== 1) return;
  const value = node.children[0]!;
  return value.kind === 'textValue' ? value.value : undefined;
}

function commonPrefix(a: string, b: string): number {
  const end = Math.min(a.length, b.length);
  let i = 0;
  while (i < end && a.charCodeAt(i) === b.charCodeAt(i)) i++;
  return i;
}

function commonSuffix(a: string, b: string): number {
  const end = Math.min(a.length, b.length);
  let i = 0;
  while (i < end && a.charCodeAt(a.length - 1 - i) === b.charCodeAt(b.length - 1 - i)) i++;
  return i;
}

/**
 * The model offset of the first difference between two revisions of one
 * paragraph, or Infinity when all its children match. Everything before
 * the first change, including the text and properties, is the same.
 */
function firstDifference(before: OoxmlElement, after: OoxmlElement): number {
  let offset = 0;
  const count = Math.min(before.children.length, after.children.length);
  for (let i = 0; i < count; i++) {
    const a = before.children[i]!;
    const b = after.children[i]!;
    if (sameNode(a, b)) {
      offset += a.kind === 'paragraphProperties' ? 0 : modelLength(a);
      continue;
    }
    if (a.kind !== 'run' || b.kind !== 'run') return offset;
    const runCount = Math.min(a.children.length, b.children.length);
    for (let c = 0; c < runCount; c++) {
      const x = a.children[c]!;
      const y = b.children[c]!;
      if (sameNode(x, y)) {
        offset += x.kind === 'runProperties' ? 0 : modelLength(x);
        continue;
      }
      // w:rPr (CT_RPr, §17.3.2.28) applies to all text of the run.
      if (c === 0 && (x.kind === 'runProperties' || y.kind === 'runProperties')) return offset;
      const p = textOf(x);
      const q = textOf(y);
      return p === undefined || q === undefined ? offset : offset + commonPrefix(p, q);
    }
    return offset;
  }
  // Do not scan both paragraphs again to decide which entry to retain.
  return before.children.length === after.children.length ? Number.POSITIVE_INFINITY : offset;
}

function paragraphLength(paragraph: OoxmlElement): number {
  let length = 0;
  for (const child of paragraph.children)
    if (child.kind !== 'paragraphProperties') length += modelLength(child);
  return length;
}

const paragraphPropertiesOf = (paragraph: OoxmlElement): OoxmlNode | undefined =>
  paragraph.children.find((child) => child.kind === 'paragraphProperties');

const runPropertiesOf = (run: OoxmlElement): OoxmlNode | undefined =>
  run.children[0]?.kind === 'runProperties' ? run.children[0] : undefined;

/** How much model text at the end of two revisions of one paragraph is the same. */
function sameEnd(before: OoxmlElement, after: OoxmlElement): number {
  let length = 0;
  for (let i = 1; i <= Math.min(before.children.length, after.children.length); i++) {
    const a = before.children[before.children.length - i]!;
    const b = after.children[after.children.length - i]!;
    if (a.kind === 'paragraphProperties' || b.kind === 'paragraphProperties') return length;
    if (sameNode(a, b)) {
      length += modelLength(a);
      continue;
    }
    if (a.kind !== 'run' || b.kind !== 'run') return length;
    const [old, now] = [runPropertiesOf(a), runPropertiesOf(b)];
    if (old !== now && !(old && now && sameNode(old, now))) return length;
    for (let c = 1; c <= Math.min(a.children.length, b.children.length); c++) {
      const x = a.children[a.children.length - c]!;
      const y = b.children[b.children.length - c]!;
      if (x === old || y === now) return length;
      if (sameNode(x, y)) {
        length += modelLength(x);
        continue;
      }
      const [p, q] = [textOf(x), textOf(y)];
      return p === undefined || q === undefined ? length : length + commonSuffix(p, q);
    }
    return length;
  }
  return length;
}

/** The model offset where the first tracked change starts, or Infinity. */
function firstRevision(paragraph: OoxmlElement): number {
  let offset = 0;
  for (const child of paragraph.children) {
    if (isRevision(child)) return offset;
    offset += child.kind === 'paragraphProperties' ? 0 : modelLength(child);
  }
  return Number.POSITIVE_INFINITY;
}

/**
 * A line the next line can start after without any state from it. It ends
 * at an ordinary space (U+0020), so no cut of an oversized word continues.
 */
function plainLineEnd(line: PendingLine): boolean {
  const text = line.spans.at(-1)?.text;
  return (
    !!text?.endsWith(' ') &&
    !line.pageBreakAfter &&
    !line.columnBreakAfter &&
    !line.manualBreakAfter &&
    !line.spaceShrink &&
    !line.borrowedSpace &&
    !line.compressesSpaces &&
    !line.firstLineOffset &&
    !line.deletedRanges?.length &&
    !line.wrapSegment &&
    !line.wrapPassages &&
    line.drawings.length === 0 &&
    !lineHangingPunctuationAdvance(line)
  );
}

/** The text of a line before the model offset `end`. */
function lineTextBefore({ spans }: PendingLine, end: number): string {
  let text = '';
  for (const { range, text: own } of spans) {
    if (range.end <= end) text += own;
    // A projected text has other lengths than its model range.
    else if (range.start < end && own.length === range.end - range.start)
      text += own.slice(0, end - range.start);
  }
  return text;
}

/** A line that shows only text, the same in every view of the changes. */
function plainLine(line: PendingLine): boolean {
  return (
    Object.isFrozen(line) &&
    line.drawings.length === 0 &&
    !line.deletedRanges?.length &&
    !line.changeSites?.length &&
    !line.anchorRevisions?.length
  );
}

/** How many leading lines of `lines` (the break before the edit) the break of `after` keeps. */
function keptLines(lines: readonly PendingLine[], after: OoxmlElement, edit: number): number {
  // The line that holds the first changed character, or the last line.
  let low = 0;
  let high = lines.length - 1;
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if (lines[mid]!.start <= edit) low = mid;
    else high = mid - 1;
  }
  let kept = low;
  // Each kept line ends where the next one starts, at an ordinary wrap.
  for (let text = ''; kept > 0; kept--) {
    const last = lines[kept - 1]!;
    const next = lines[kept]!;
    text = lineTextBefore(next, edit) + text;
    if (WORD_AND_NEXT.test(text) && last.end === next.start && plainLineEnd(last)) break;
  }
  if (kept === 0) return 0;
  // A kept line holds no tracked change: a view or author filter can show
  // it another way. Both revisions are the same before the edit.
  if (lines[kept]!.start > firstRevision(after)) return 0;
  for (let i = 0; i < kept; i++) {
    const line = lines[i]!;
    if (!plainLine(line) || (i > 0 && lines[i - 1]!.end !== line.start)) return 0;
  }
  return kept;
}

/** The lines of the old break that the text below the edit can go on with. */
interface LinesBelow {
  /** How far their offsets move. */
  readonly by: number;
  /** The place in the old break, by the start of the line in the new text. */
  readonly at: ReadonlyMap<number, number>;
}

function linesBelow(
  lines: readonly PendingLine[],
  before: OoxmlElement,
  after: OoxmlElement,
  edit: number
): LinesBelow | null {
  if (!Number.isFinite(edit)) return null;
  if (Number.isFinite(firstRevision(before)) || Number.isFinite(firstRevision(after))) return null;
  const [old, now] = [paragraphLength(before), paragraphLength(after)];
  const same = Math.min(sameEnd(before, after), Math.min(old, now) - edit);
  const by = now - old;
  const at = new Map<number, number>();
  for (let index = lines.length - 1; index > 0; index--) {
    const line = lines[index]!;
    const above = lines[index - 1]!;
    if (line.start < old - same || !plainLine(line) || line.firstLineOffset) break;
    if (above.end === line.start && plainLineEnd(above)) at.set(line.start + by, index);
  }
  return at.size > 0 ? { by, at } : null;
}

/** An old line at its place in the new text. */
function movedLine(line: PendingLine, by: number): PendingLine {
  if (by === 0) return line;
  return copyLineHangingPunctuation(
    line,
    Object.freeze({
      ...line,
      start: line.start + by,
      end: line.end + by,
      spans: line.spans.map((span) =>
        Object.freeze({
          ...span,
          range: { ...span.range, start: span.range.start + by, end: span.range.end + by },
        })
      ),
    })
  );
}

function eligible(paragraph: OoxmlNode): paragraph is OoxmlElement {
  return (
    paragraph.kind === 'paragraph' &&
    !styleSeparatorMembersOf(paragraph) &&
    !paragraphMergeGroupOf(paragraph) &&
    (ordinaryBreakParagraph(paragraph) || editableTableParagraph(paragraph, true)) &&
    simpleParagraph(paragraph)
  );
}

/**
 * The lines of a paragraph after an edit: those of the break before that the edit leaves, and new
 * ones between them. `lines` broke `before` with the inputs of `request`, and only the content of
 * the paragraph is another one. The lines must be frozen, as {@link frozenLine} leaves them.
 * Undefined to break in full. `breakTail` breaks the request from its `flow.startOffset`.
 */
export function linesAfterEdit(
  before: OoxmlElement,
  lines: readonly PendingLine[],
  request: Request,
  breakTail: (request: Request) => readonly PendingLine[]
): readonly PendingLine[] | undefined {
  const after = request.paragraph;
  if (!eligible(before) || !eligible(after) || !breaksLineByLine(request)) return;
  const [old, now] = [paragraphPropertiesOf(before), paragraphPropertiesOf(after)];
  if (old !== now && !(old && now && sameNode(old, now))) return;
  const edit = firstDifference(before, after);
  const kept = keptLines(lines, after, edit);
  const below = linesBelow(lines, before, after, edit);
  if (kept === 0 && !below) return;
  const startOffset = kept > 0 ? lines[kept]!.start : 0;
  const stopsAfter = (line: PendingLine): boolean =>
    below !== null && below.at.has(line.end) && plainLineEnd(line);
  const broken = breakTail({
    ...request,
    flow: {
      ...request.flow,
      ...(kept > 0 ? { startOffset } : {}),
      ...(below ? { stopsAfter } : {}),
    },
  });
  const last = broken.at(-1);
  // The tail must start where the kept lines end, and its first line is no
  // first line of the paragraph.
  if (!last || broken[0]!.start !== startOffset || (kept > 0 && broken[0]!.firstLineOffset)) return;
  const from = stopsAfter(last) ? below!.at.get(last.end)! : lines.length;
  if (observed) {
    observed.kept += kept + lines.length - from;
    observed.broken += broken.length;
  }
  return [
    ...lines.slice(0, kept),
    ...broken.map(frozenLine),
    ...lines.slice(from).map((line) => movedLine(line, below!.by)),
  ];
}
