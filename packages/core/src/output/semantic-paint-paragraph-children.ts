import type { RevisionAttribution } from '../layout/revision-projection.ts';
import { collectLineRevisions } from './semantic-paint-change-bars.ts';
import { paragraphIsRtl } from '../layout/rtl-paragraph.ts';
import type {
  LineRecord,
  ParagraphFragmentRecord,
  StyleSpanRecord,
} from '../layout/semantic-records.ts';
import type { AutomaticTextCss } from './semantic-paint-automatic-text.ts';
import { sameRecordExcept } from './semantic-paint-record-equality.ts';
import { interSpanGapBefore } from './semantic-paint-letter-gap.ts';
import { plainLineForPaint } from './plain-line-paint.ts';
import { PARAGRAPH_BOUNDARY_CLASS } from './semantic-paragraph-boundary.ts';
import { lineTerminatorEdge } from './semantic-paragraph-marks.ts';

// Only the painter owns the nodes recorded here. Hosts can attach controls to a paragraph.
const ownedChildren = new WeakMap<HTMLElement, readonly HTMLElement[]>();

const PLAIN_LATIN_SPAN = /^[\x20-\x7e\u00c0-\u017f]+$/;

// The fields an edit of plain text moves. Every other field must be equal, so a field that
// paint starts to read, such as a format revision, refuses the patch without a new check here.
const EDITED_FRAGMENT: ReadonlySet<string> = new Set(['lines', 'range']);
/** A line id names the offset where the line starts, so it moves with the text before it. */
const EDITED_LINE: ReadonlySet<string> = new Set(['spans', 'range', 'id']);
const EDITED_SPAN: ReadonlySet<string> = new Set(['text', 'range', 'box', 'caretEdges']);
const NO_GAP_RANK = (): number => 0;
/** The line is a new record that shows the same. */
const NOTHING_TO_WRITE = (): void => {};

function isSimpleLiteralSpan(span: StyleSpanRecord): boolean {
  const { style } = span;
  return (
    !span.projected &&
    !span.unsupported &&
    !span.noteSeparator &&
    !span.equation &&
    !span.inlineWidget &&
    !span.fieldAtom &&
    !span.link &&
    !span.revisions?.length &&
    !span.changeSites?.length &&
    !span.syntheticBold &&
    !span.lineEndWhitespace &&
    !span.wrapAdvanceBefore &&
    span.glyphOffsetPt === undefined &&
    !style.underline &&
    !style.strike &&
    !style.doubleStrike &&
    !style.shading &&
    !style.highlight &&
    !style.shaping &&
    !style.border &&
    !style.ligatures &&
    style.horizontalScalePercent === 100 &&
    style.characterSpacingPt === 0 &&
    span.range.end > span.range.start &&
    span.text.length === span.range.end - span.range.start &&
    PLAIN_LATIN_SPAN.test(span.text)
  );
}

/** Whether the run painted for `before` shows `after` once its text and its offsets are written. */
function sameRunButText(before: StyleSpanRecord, after: StyleSpanRecord): boolean {
  if (before === after) return true;
  if (
    before.range.paragraphId !== after.range.paragraphId ||
    before.box.y !== after.box.y ||
    before.box.height !== after.box.height ||
    !sameRecordExcept(before, after, EDITED_SPAN)
  )
    return false;
  return before.text === after.text
    ? before.box.width === after.box.width
    : isSimpleLiteralSpan(before) && isSimpleLiteralSpan(after);
}

/** The writes that make the element of `before` show `after`, or null when it needs new runs. */
function planLineTextPatch(
  element: HTMLElement,
  before: LineRecord,
  after: LineRecord,
  rtl: boolean,
  scale: number
): (() => void) | null {
  if (
    before.spans.length !== after.spans.length ||
    before.spans.length === 0 ||
    !sameRecordExcept(before, after, EDITED_LINE) ||
    after.drawings?.length ||
    after.hangingMarkBlank ||
    after.deletedRanges?.length ||
    after.anchorRevisions?.length ||
    after.changeSites?.length ||
    after.characterFillBand ||
    before.spans[0]!.box.x !== after.spans[0]!.box.x
  )
    return null;
  const runs = ownedChildren.get(element);
  const trailing = runs?.[after.spans.length];
  if (
    !runs ||
    runs.length > after.spans.length + 1 ||
    runs.length !== element.childNodes.length ||
    (trailing && (!paragraphBoundary(trailing) || trailing.parentNode !== element))
  )
    return null;
  for (let index = 0; index < after.spans.length; index += 1) {
    const [old, next] = [before.spans[index]!, after.spans[index]!];
    const run = runs[index];
    if (
      !plainRun(run) ||
      run.parentNode !== element ||
      run.dataset.paragraphId !== old.range.paragraphId ||
      run.dataset.start !== String(old.range.start) ||
      !sameRunButText(old, next) ||
      interSpanGapBefore(before, index, NO_GAP_RANK) !==
        interSpanGapBefore(after, index, NO_GAP_RANK)
    )
      return null;
  }
  const same =
    before.id === after.id &&
    before.spans.every((old, index) => {
      const { text, range } = after.spans[index]!;
      return old.text === text && old.range.start === range.start && old.range.end === range.end;
    });
  if (same) return NOTHING_TO_WRITE;
  const boundaryLeft = trailing
    ? `${(lineTerminatorEdge(after, rtl).x - after.contentX) * scale}px`
    : null;
  return () => {
    if (before.id !== after.id) element.dataset.lineId = after.id;
    for (let index = 0; index < after.spans.length; index += 1) {
      const [old, { text, range }] = [before.spans[index]!, after.spans[index]!];
      const run = runs[index]!;
      if (old.text !== text) setRunText(run.firstChild as Text, text);
      if (old.range.start !== range.start) run.dataset.start = String(range.start);
      if (old.range.end !== range.end) run.dataset.end = String(range.end);
    }
    if (trailing && boundaryLeft !== null && trailing.style.left !== boundaryLeft)
      trailing.style.left = boundaryLeft;
  };
}

/**
 * Plan the update of a painted paragraph whose lines kept their places: the text of plain runs,
 * and the offsets of every run after them. Returns null for any structural or styled change.
 */
export function planPlainParagraphTextPatch(
  root: HTMLElement,
  from: ParagraphFragmentRecord,
  to: ParagraphFragmentRecord,
  scale: number
): (() => void) | null {
  if (from.lines.length !== to.lines.length || !sameRecordExcept(from, to, EDITED_FRAGMENT))
    return null;
  const children = ownedChildren.get(root);
  if (!children) return null;
  const rtl = paragraphIsRtl(to.props);
  const writes: (() => void)[] = [];
  let child = 0;
  for (let index = 0; index < to.lines.length; index += 1) {
    const [old, next] = [from.lines[index]!, to.lines[index]!];
    while (child < children.length && children[child]!.dataset.lineId !== old.id) child += 1;
    const element = children[child];
    if (!element || element.parentNode !== root) return null;
    if (old === next) continue;
    const write = planLineTextPatch(
      element,
      plainLineForPaint(old),
      plainLineForPaint(next),
      rtl,
      scale
    );
    if (!write) return null;
    if (write !== NOTHING_TO_WRITE) writes.push(write);
  }
  return writes.length === 0
    ? null
    : () => {
        for (const write of writes) write();
      };
}

/** Paints a paragraph of the page anew. In a cell, `automaticText` is the text color of the cell. */
export type RepaintParagraph = (
  fragment: ParagraphFragmentRecord,
  automaticText?: AutomaticTextCss
) => HTMLElement;

const NOTHING_EDITED: ReadonlySet<string> = new Set();
/** The look of the line in an empty paragraph goes with the first letter. It stays inside as well. */
const REPAINTED_FRAGMENT: ReadonlySet<string> = new Set([
  ...EDITED_FRAGMENT,
  'emptyParagraphStyle',
]);

/** Whether all that the lines show stands inside the paragraph, and none of it on the sheet. */
function linesStandAlone(fragment: ParagraphFragmentRecord): boolean {
  const revisions: RevisionAttribution[] = [];
  for (const line of fragment.lines) collectLineRevisions(line, revisions);
  if (revisions.length > 0) return false;
  return fragment.lines.every(
    (line) =>
      !line.drawings?.length &&
      !line.deletedRanges?.length &&
      !line.characterFillBand &&
      line.spans.every(
        (span) =>
          !span.projected &&
          !span.unsupported &&
          !span.noteSeparator &&
          !span.equation &&
          !span.inlineWidget &&
          !span.fieldAtom &&
          !span.tabLeader &&
          !span.changeSites?.length
      )
  );
}

/**
 * Plan the update of a paragraph that kept its box and its number of lines: the changed text, or
 * else its new runs inside the element that stands. A space at the end of a line is a run of its
 * own, so each new word at the end of a paragraph changes the runs.
 */
export function planParagraphPatch(
  root: HTMLElement,
  from: ParagraphFragmentRecord,
  to: ParagraphFragmentRecord,
  scale: number,
  repaint: (fragment: ParagraphFragmentRecord) => HTMLElement
): (() => void) | null {
  const text = planPlainParagraphTextPatch(root, from, to, scale);
  if (text) return text;
  if (
    from.lines.length !== to.lines.length ||
    !sameRecordExcept(from, to, REPAINTED_FRAGMENT) ||
    sameRecordExcept(from, to, NOTHING_EDITED) ||
    !linesStandAlone(from) ||
    !linesStandAlone(to)
  )
    return null;
  const fresh = repaint(to);
  return canRetainPaintedParagraph(root, fresh)
    ? () => reconcileParagraphChildren(root, fresh)
    : null;
}

export function recordParagraphChildren(root: HTMLElement): HTMLElement {
  const children = Array.from(root.children) as HTMLElement[];
  for (const child of children) {
    if (!child.dataset.lineId) continue;
    const runs = Array.from(child.children) as HTMLElement[];
    ownedChildren.set(child, runs);
    for (const run of runs) {
      if (run.dataset.docxLink) ownedChildren.set(run, Array.from(run.children) as HTMLElement[]);
    }
  }
  ownedChildren.set(root, children);
  return root;
}

function copyAttributes(target: HTMLElement, source: HTMLElement): void {
  for (const name of target.getAttributeNames()) {
    if (!source.hasAttribute(name)) target.removeAttribute(name);
  }
  for (const attr of Array.from(source.attributes)) {
    if (target.getAttribute(attr.name) !== attr.value) target.setAttribute(attr.name, attr.value);
  }
}

function setRunText(node: Text, value: string): void {
  // The space at the end of a full line is a run of its own. It leaves this run in the step that
  // puts in the letter which fills the line, and it goes first, so the rest is one insertion.
  const words = node.data.trimEnd().length;
  if (words < node.data.length && !value.endsWith(' '))
    node.deleteData(words, node.data.length - words);
  const before = node.data;
  if (before === value) return;
  let start = 0;
  let end = 0;
  const common = Math.min(before.length, value.length);
  while (start < common && before[start] === value[start]) start++;
  while (end < common - start && before[before.length - end - 1] === value[value.length - end - 1])
    end++;
  const removed = before.length - start - end;
  const added = value.slice(start, value.length - end);
  if (removed > 0 || start === 0) {
    node.replaceData(start, removed, added);
    return;
  }
  // A caret at the offset of an insertion stays before the new text (DOM Standard, "replace data",
  // steps 8 to 11), and the editor would have to write the selection after every typed letter.
  // Put in before the letter that precedes it, the text takes that caret along; the letter then
  // stands twice, and its old copy goes.
  node.insertData(start - 1, before[start - 1]! + added);
  node.deleteData(start + added.length, 1);
}

function plainRun(node: HTMLElement | undefined): node is HTMLElement {
  return (
    node?.tagName === 'SPAN' &&
    node.classList.contains('layout-run-text') &&
    node.childNodes.length === 1 &&
    node.firstChild?.nodeType === 3
  );
}

function paragraphBoundary(node: HTMLElement): boolean {
  return (
    node.classList.contains(PARAGRAPH_BOUNDARY_CLASS) &&
    node.childNodes.length === 1 &&
    node.firstElementChild?.tagName === 'BR'
  );
}

function reconcileOwned(
  root: HTMLElement,
  fresh: HTMLElement,
  choose: (child: HTMLElement, index: number) => HTMLElement
): void {
  const old = ownedChildren.get(root)!;
  const next = Array.from(fresh.children, (child, index) => choose(child as HTMLElement, index));
  const kept = new Set(next);
  const replacing = new Set(old);
  // Remove retired furniture before ordering survivors. Moving a surviving line
  // across a retired sibling can disconnect a browser selection in that line.
  let tail: ChildNode | null = null;
  for (const child of old) if (child.parentNode === root) tail = child.nextSibling;
  for (const child of old) {
    if (!kept.has(child) && child.parentNode === root) child.remove();
  }
  let cursor = root.firstElementChild as HTMLElement | null;
  for (const child of next) {
    while (cursor && !replacing.has(cursor))
      cursor = cursor.nextElementSibling as HTMLElement | null;
    if (cursor === child) cursor = cursor.nextElementSibling as HTMLElement | null;
    else root.insertBefore(child, cursor ?? tail);
  }
  ownedChildren.set(root, next);
}

function runIdentity(run: HTMLElement): string | undefined {
  if (run.dataset.docxLink) return `link:${run.dataset.docxLink}`;
  if (run.dataset.docxInlineWidget) return `widget:${run.dataset.docxInlineWidget}`;
  return undefined;
}

/**
 * Remove what the painter did not put into a line or a link. An input method can write a bare
 * text node or a copied span beside an inline picture, and the committed text is then in the
 * fresh paint too. A host marks the elements that it owns.
 */
function removeForeignChildren(parent: HTMLElement, owned: readonly HTMLElement[]): void {
  if (parent.childNodes.length === owned.length) {
    let at = 0;
    for (let node = parent.firstChild; node && node === owned[at]; node = node.nextSibling) at++;
    if (at === owned.length) return;
  }
  const painted = new Set<Node>(owned);
  for (const node of Array.from(parent.childNodes)) {
    if (painted.has(node)) continue;
    const element = node.nodeType === 1 ? (node as HTMLElement) : null;
    if (element?.hasAttribute('data-docx-host-ui') || element?.hasAttribute('data-docx-caret'))
      continue;
    node.remove();
  }
}

function updateRuns(parent: HTMLElement, fresh: HTMLElement): void {
  const runs = ownedChildren.get(parent)!;
  removeForeignChildren(parent, runs);
  const keyed = new Map<string, HTMLElement | null>();
  for (const run of runs) {
    const key = runIdentity(run);
    if (key) keyed.set(key, keyed.has(key) ? null : run);
  }
  const used = new Set<HTMLElement>();
  reconcileOwned(parent, fresh, (child, index) => {
    const key = runIdentity(child);
    const old = (key && keyed.get(key)) || runs[index];
    if (!old || used.has(old) || old.parentNode !== parent || runIdentity(old) !== key)
      return child;
    if (child.dataset.docxLink && ownedChildren.has(old)) {
      used.add(old);
      copyAttributes(old, child);
      updateRuns(old, child);
      return old;
    }
    if (
      paragraphBoundary(old) &&
      paragraphBoundary(child) &&
      old.firstChild!.isEqualNode(child.firstChild)
    ) {
      used.add(old);
      copyAttributes(old, child);
      return old;
    }
    if (!plainRun(old) || !plainRun(child)) return child;
    used.add(old);
    copyAttributes(old, child);
    setRunText(old.firstChild as Text, child.textContent ?? '');
    return old;
  });
}

/** Keep text and its browser selection connected. Replace opaque paint at its own position. */
export function reconcileParagraphChildren(root: HTMLElement, fresh: HTMLElement): void {
  const old = ownedChildren.get(root)!;
  const oldLines = old.filter((child) => child.dataset.lineId);
  const lines = new Map(oldLines.map((line) => [line.dataset.lineId, line]));
  const nextIds = new Set(
    Array.from(fresh.children, (child) => (child as HTMLElement).dataset.lineId)
  );
  let index = 0;
  reconcileOwned(root, fresh, (source) => {
    const id = source.dataset.lineId;
    if (!id) return source;
    const adjacent = oldLines[index++];
    let line = lines.get(id);
    // A preceding insertion changes the start offset in later line IDs.
    // Reserve exact matches, then keep text rows whose children all belong to paint.
    if (!line && adjacent && !nextIds.has(adjacent.dataset.lineId)) {
      const runs = ownedChildren.get(adjacent);
      if (
        runs?.length === adjacent.childNodes.length &&
        runs.every(
          (run) => run.parentNode === adjacent && (paragraphBoundary(run) || plainRun(run))
        )
      ) {
        line = adjacent;
      }
    }
    const runs = line && ownedChildren.get(line);
    if (!line || line.parentNode !== root || !runs) return source;
    copyAttributes(line, source);
    updateRuns(line, source);
    return line;
  });
}

const boxProperties = new Set(['top', 'left', 'width', 'height']);

export function canRetainPaintedParagraph(root: HTMLElement, fresh: HTMLElement): boolean {
  if (!ownedChildren.has(root) || root.attributes.length !== fresh.attributes.length) return false;
  for (const attr of Array.from(fresh.attributes)) {
    if (attr.name !== 'style' && root.getAttribute(attr.name) !== attr.value) return false;
  }
  // Flow can move or grow a paragraph across edits. Keep the element while
  // layout updates its box, including when a word wraps to a second line.
  if (root.style.cssText === fresh.style.cssText) return true;
  for (const style of [root.style, fresh.style]) {
    for (let i = 0; i < style.length; i++) {
      const property = style.item(i);
      if (
        !boxProperties.has(property) &&
        root.style.getPropertyValue(property) !== fresh.style.getPropertyValue(property)
      )
        return false;
    }
  }
  return true;
}

export function retainPaintedParagraph(
  root: HTMLElement | undefined,
  fresh: HTMLElement
): HTMLElement {
  if (!root || !canRetainPaintedParagraph(root, fresh)) return fresh;
  if (root.style.cssText !== fresh.style.cssText) root.style.cssText = fresh.style.cssText;
  reconcileParagraphChildren(root, fresh);
  return root;
}

export function retainOrPatchParagraph(
  prior: readonly [unknown, HTMLElement] | undefined,
  fragment: ParagraphFragmentRecord,
  content: HTMLElement,
  retainParagraphs: boolean,
  scale: number,
  paintFresh: () => HTMLElement
): HTMLElement {
  const reusable =
    retainParagraphs &&
    prior &&
    (prior[0] as ParagraphFragmentRecord).kind === 'paragraph' &&
    prior[1].parentNode === content
      ? prior
      : undefined;
  if (reusable) {
    const patch = planPlainParagraphTextPatch(
      reusable[1],
      reusable[0] as ParagraphFragmentRecord,
      fragment,
      scale
    );
    if (patch) {
      patch();
      return reusable[1];
    }
  }
  return retainPaintedParagraph(reusable?.[1], paintFresh());
}
