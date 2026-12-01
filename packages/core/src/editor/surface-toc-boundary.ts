import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { selectionRects } from '../layout/selection-rects.ts';
import type {
  ContentControlBoundaryRecord,
  LayoutBox,
  PageRecord,
  SemanticLayout,
  TextMeasurer,
} from '../layout/semantic-records.ts';
import { tocParagraphRanges, type TocParagraphRange } from './surface-toc-ranges.ts';
// TOC hover geometry for both authored content controls and plain complex fields.
import { contentControlsInLayout } from '../layout/semantic-interaction.ts';
import type { DetectedToc } from '../store/package/toc-detect.ts';
import { paragraphFragmentsOf } from '../layout/semantic-record-queries.ts';
import { paragraphContentBounds } from '../layout/paragraph-content-bounds.ts';

interface IndexedTocRanges {
  readonly ranges: readonly TocParagraphRange[];
  readonly byParagraph: ReadonlyMap<string, TocParagraphRange>;
  readonly partialRanges: readonly TocParagraphRange[];
  readonly pageWholeBoxes: WeakMap<PageRecord, LayoutBox | null>;
}

const indexedByAllRanges = new WeakMap<
  readonly TocParagraphRange[],
  Map<string, IndexedTocRanges>
>();

function indexedTocRangesFor(
  allRanges: readonly TocParagraphRange[],
  tocId: string
): IndexedTocRanges {
  let byToc = indexedByAllRanges.get(allRanges);
  if (!byToc) {
    byToc = new Map();
    indexedByAllRanges.set(allRanges, byToc);
  }
  let entry = byToc.get(tocId);
  if (entry) return entry;
  const ranges: TocParagraphRange[] = [];
  const byParagraph = new Map<string, TocParagraphRange>();
  const partialRanges: TocParagraphRange[] = [];
  for (let i = 0; i < allRanges.length; i += 1) {
    const range = allRanges[i]!;
    if (range.toc.id !== tocId) continue;
    ranges.push(range);
    byParagraph.set(range.paragraphId, range);
    if (range.start > 0 || range.end < range.length) partialRanges.push(range);
  }
  entry = {
    ranges,
    byParagraph,
    partialRanges,
    pageWholeBoxes: new WeakMap(),
  };
  byToc.set(tocId, entry);
  return entry;
}

function wholeParagraphBoxOnPage(
  page: PageRecord,
  indexed: IndexedTocRanges
): LayoutBox | null {
  const cached = indexed.pageWholeBoxes.get(page);
  if (cached !== undefined) return cached;
  const paragraphs = paragraphFragmentsOf(page);
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  let found = false;
  for (let i = 0; i < paragraphs.length; i += 1) {
    const fragment = paragraphs[i]!;
    const range = indexed.byParagraph.get(fragment.paragraphId);
    if (!range || range.start !== 0 || range.end !== range.length) continue;
    const box = paragraphContentBounds(fragment);
    if (box.x < left) left = box.x;
    if (box.y < top) top = box.y;
    if (box.x + box.width > right) right = box.x + box.width;
    if (box.y + box.height > bottom) bottom = box.y + box.height;
    found = true;
  }
  const result = found
    ? { x: left, y: top, width: right - left, height: bottom - top }
    : null;
  indexed.pageWholeBoxes.set(page, result);
  return result;
}

export function tocBoundaryForLayout(
  toc: DetectedToc,
  currentLayout: SemanticLayout,
  part: OoxmlPart,
  measurer: TextMeasurer
): {
  readonly tocId: string;
  readonly boundary: ContentControlBoundaryRecord;
  readonly additional: boolean;
} | null {
  const existing = toc.contentControlId
    ? contentControlsInLayout(currentLayout).find((control) => control.id === toc.contentControlId)
    : undefined;
  const allRanges = tocParagraphRanges(part);
  const indexed = indexedTocRangesFor(allRanges, toc.id);
  const partial = indexed.partialRanges.length > 0;
  if (existing && !partial) return { tocId: toc.id, boundary: existing, additional: false };

  let partialByPage: Map<number, LayoutBox[]> | null = null;
  if (partial) {
    for (let i = 0; i < indexed.partialRanges.length; i += 1) {
      const range = indexed.partialRanges[i]!;
      const rects = selectionRects(
        currentLayout,
        {
          anchor: { paragraphId: range.paragraphId, offset: range.start },
          head: { paragraphId: range.paragraphId, offset: range.end },
        },
        [range.paragraphId],
        measurer
      );
      for (let j = 0; j < rects.length; j += 1) {
        const rect = rects[j]!;
        if (!partialByPage) partialByPage = new Map();
        let list = partialByPage.get(rect.pageIndex);
        if (!list) {
          list = [];
          partialByPage.set(rect.pageIndex, list);
        }
        list.push(rect);
      }
    }
  }

  const fragments: { readonly pageIndex: number; readonly box: LayoutBox }[] = [];
  for (let i = 0; i < currentLayout.pages.length; i += 1) {
    const page = currentLayout.pages[i]!;
    const whole = wholeParagraphBoxOnPage(page, indexed);
    const partials = partialByPage?.get(page.index);
    if (!whole && (!partials || partials.length === 0)) continue;
    if (whole && (!partials || partials.length === 0)) {
      fragments.push({ pageIndex: page.index, box: whole });
      continue;
    }
    let left = whole ? whole.x : Infinity;
    let top = whole ? whole.y : Infinity;
    let right = whole ? whole.x + whole.width : -Infinity;
    let bottom = whole ? whole.y + whole.height : -Infinity;
    if (partials) {
      for (let j = 0; j < partials.length; j += 1) {
        const box = partials[j]!;
        if (box.x < left) left = box.x;
        if (box.y < top) top = box.y;
        if (box.x + box.width > right) right = box.x + box.width;
        if (box.y + box.height > bottom) bottom = box.y + box.height;
      }
    }
    fragments.push({
      pageIndex: page.index,
      box: { x: left, y: top, width: right - left, height: bottom - top },
    });
  }
  if (fragments.length === 0) return null;
  return {
    tocId: toc.id,
    additional: true,
    boundary: {
      id: `toc:${toc.id}`,
      controlType: 'richText',
      lock: 'unlocked',
      effectiveLock: 'unlocked',
      placeholder: false,
      bound: false,
      nestingDepth: 0,
      level: 'block',
      fragments,
    },
  };
}
