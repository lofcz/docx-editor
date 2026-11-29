import { paragraphIsRtl } from '../layout/rtl-paragraph.ts';
import type { ParagraphFragmentRecord, StyleSpanRecord } from '../layout/semantic-records.ts';
import { plainLineForPaint } from './plain-line-paint.ts';
import { sameDataWithin } from './semantic-paint-record-equality.ts';
import { PARAGRAPH_BOUNDARY_CLASS } from './semantic-paragraph-boundary.ts';
import { lineTerminatorEdge } from './semantic-paragraph-marks.ts';

// Only the painter owns the nodes recorded here. Hosts can attach controls to a paragraph.
const ownedChildren = new WeakMap<HTMLElement, readonly HTMLElement[]>();

const PLAIN_LATIN_SPAN = /^[\x20-\x7e\u00c0-\u017f]+$/;

function sameBox(
  a: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  b: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
): boolean {
  return a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height;
}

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

/**
 * Plan a zero-allocation in-place text update when only one plain literal line changed text
 * without changing paragraph or line geometry. Returns null for any structural or styled change.
 */
export function planPlainParagraphTextPatch(
  root: HTMLElement,
  from: ParagraphFragmentRecord,
  to: ParagraphFragmentRecord,
  scale: number
): (() => void) | null {
  if (
    from.id !== to.id ||
    from.paragraphId !== to.paragraphId ||
    from.fragmentIndex !== to.fragmentIndex ||
    from.paragraphEnd !== to.paragraphEnd ||
    from.localPlaceholder !== to.localPlaceholder ||
    from.outOfFlow !== to.outOfFlow ||
    from.clipToBox !== to.clipToBox ||
    from.positionedFrame !== to.positionedFrame ||
    !sameBox(from.box, to.box) ||
    from.styleId !== to.styleId ||
    !sameDataWithin(from.props, to.props, 2000) ||
    !sameDataWithin(from.marker, to.marker, 2000) ||
    from.shading !== to.shading ||
    !sameDataWithin(from.shadingBox, to.shadingBox, 200) ||
    !sameDataWithin(from.borders, to.borders, 2000) ||
    !sameDataWithin(from.bottomBorder, to.bottomBorder, 200) ||
    !sameDataWithin(from.markRevisions, to.markRevisions, 200) ||
    !sameDataWithin(from.markFormatRevision, to.markFormatRevision, 200) ||
    !sameDataWithin(from.markChangeSites, to.markChangeSites, 200) ||
    from.lines.length !== to.lines.length
  ) {
    return null;
  }
  let changedIndex = -1;
  for (let i = 0; i < to.lines.length; i++) {
    if (from.lines[i] === to.lines[i]) continue;
    if (changedIndex !== -1) return null;
    changedIndex = i;
  }
  if (changedIndex === -1) return null;
  const oldLine = plainLineForPaint(from.lines[changedIndex]!);
  const newLine = plainLineForPaint(to.lines[changedIndex]!);
  if (
    oldLine.id !== newLine.id ||
    !sameBox(oldLine.box, newLine.box) ||
    oldLine.contentX !== newLine.contentX ||
    oldLine.baseline !== newLine.baseline ||
    oldLine.leading !== newLine.leading ||
    oldLine.drawings?.length ||
    newLine.drawings?.length ||
    oldLine.hangingMarkBlank ||
    newLine.hangingMarkBlank ||
    oldLine.deletedRanges?.length ||
    newLine.deletedRanges?.length ||
    oldLine.anchorRevisions?.length ||
    newLine.anchorRevisions?.length ||
    oldLine.changeSites?.length ||
    newLine.changeSites?.length ||
    oldLine.characterFillBand ||
    newLine.characterFillBand ||
    oldLine.spans.length !== 1 ||
    newLine.spans.length !== 1
  ) {
    return null;
  }
  const oldSpan = oldLine.spans[0]!;
  const newSpan = newLine.spans[0]!;
  if (
    oldSpan.range.paragraphId !== newSpan.range.paragraphId ||
    oldSpan.range.start !== newSpan.range.start ||
    !sameDataWithin(oldSpan.style, newSpan.style, 500) ||
    oldSpan.fontSlot !== newSpan.fontSlot ||
    oldSpan.box.x !== newSpan.box.x ||
    oldSpan.box.y !== newSpan.box.y ||
    oldSpan.box.height !== newSpan.box.height ||
    !isSimpleLiteralSpan(oldSpan) ||
    !isSimpleLiteralSpan(newSpan)
  ) {
    return null;
  }
  const children = ownedChildren.get(root);
  if (!children) return null;
  const lineEl = children.find((child) => child.dataset.lineId === newLine.id);
  if (!lineEl || lineEl.parentNode !== root) return null;
  const runs = ownedChildren.get(lineEl);
  if (!runs || runs.length < 1 || runs.length > 2) return null;
  const spanEl = runs[0]!;
  if (
    !plainRun(spanEl) ||
    spanEl.parentNode !== lineEl ||
    spanEl.dataset.paragraphId !== newSpan.range.paragraphId ||
    spanEl.dataset.start !== String(newSpan.range.start)
  ) {
    return null;
  }
  const trailing = runs[1];
  if (trailing && (!paragraphBoundary(trailing) || trailing.parentNode !== lineEl)) {
    return null;
  }
  const nextEnd = String(newSpan.range.end);
  const nextBoundaryLeft = trailing
    ? `${(lineTerminatorEdge(newLine, paragraphIsRtl(to.props)).x - newLine.contentX) * scale}px`
    : null;
  return () => {
    setRunText(spanEl.firstChild as Text, newSpan.text);
    if (spanEl.dataset.end !== nextEnd) spanEl.dataset.end = nextEnd;
    if (trailing && nextBoundaryLeft !== null && trailing.style.left !== nextBoundaryLeft) {
      trailing.style.left = nextBoundaryLeft;
    }
  };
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
  const before = node.data;
  if (before === value) return;
  let start = 0;
  let end = 0;
  const common = Math.min(before.length, value.length);
  while (start < common && before[start] === value[start]) start++;
  while (end < common - start && before[before.length - end - 1] === value[value.length - end - 1])
    end++;
  node.replaceData(start, before.length - start - end, value.slice(start, value.length - end));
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

function updateRuns(parent: HTMLElement, fresh: HTMLElement): void {
  const runs = ownedChildren.get(parent)!;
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
