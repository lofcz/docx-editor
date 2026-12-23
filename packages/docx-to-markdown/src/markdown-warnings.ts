import type {
  AnchoredDrawingRecord,
  BlockFragmentRecord,
  InlineDrawingRecord,
  PageRecord,
} from '@docx-editor.dev/core/layout';
import type { ExportSemanticLayout } from '@docx-editor.dev/core/export';
import type { MarkdownWarning } from './markdown-types.ts';
import { drawingKey, exportedResource, type MediaRendering } from './markdown-media.ts';

type Drawing = InlineDrawingRecord | AnchoredDrawingRecord;

const EMPTY_DRAWINGS: readonly Drawing[] = Object.freeze([]);
const pageDrawingsCache = new WeakMap<PageRecord, readonly Drawing[]>();

function collectBlockDrawings(blocks: readonly BlockFragmentRecord[], out: Drawing[]): void {
  for (let i = 0; i < blocks.length; i += 1) {
    const block = blocks[i]!;
    if (block.kind === 'paragraph') {
      const lines = block.lines;
      for (let l = 0; l < lines.length; l += 1) {
        const drawings = lines[l]!.drawings;
        if (drawings && drawings.length > 0) {
          for (let d = 0; d < drawings.length; d += 1) out.push(drawings[d]!);
        }
      }
    } else {
      const rows = block.rows;
      for (let r = 0; r < rows.length; r += 1) {
        const cells = rows[r]!.cells;
        for (let c = 0; c < cells.length; c += 1) {
          collectBlockDrawings(cells[c]!.blocks, out);
        }
      }
    }
  }
}

/**
 * A text box, also one with a picture in it: a legacy box of that kind is laid out as a group of
 * the picture and one text of the size of the box.
 */
function isTextbox({ textboxStory, groupTextboxStories, width, height }: Drawing): boolean {
  return (
    textboxStory !== undefined ||
    !!groupTextboxStories?.some(
      ({ box }) => Math.abs(box.width - width) < 1 && Math.abs(box.height - height) < 1
    )
  );
}

function pageNonTextboxDrawings(page: PageRecord): readonly Drawing[] {
  const cached = pageDrawingsCache.get(page);
  if (cached !== undefined) return cached;
  const out: Drawing[] = [];
  if (page.anchoredDrawings) {
    for (let i = 0; i < page.anchoredDrawings.length; i += 1) out.push(page.anchoredDrawings[i]!);
  }
  collectBlockDrawings(page.fragments, out);
  if (page.header) {
    if (page.header.anchoredDrawings) {
      for (let i = 0; i < page.header.anchoredDrawings.length; i += 1)
        out.push(page.header.anchoredDrawings[i]!);
    }
    collectBlockDrawings(page.header.fragments, out);
  }
  if (page.footer) {
    if (page.footer.anchoredDrawings) {
      for (let i = 0; i < page.footer.anchoredDrawings.length; i += 1)
        out.push(page.footer.anchoredDrawings[i]!);
    }
    collectBlockDrawings(page.footer.fragments, out);
  }
  if (page.footnotes) {
    if (page.footnotes.separator) collectBlockDrawings(page.footnotes.separator.fragments, out);
    if (page.footnotes.continuationNotice)
      collectBlockDrawings(page.footnotes.continuationNotice.fragments, out);
    for (let i = 0; i < page.footnotes.notes.length; i += 1) {
      collectBlockDrawings(page.footnotes.notes[i]!.fragments, out);
    }
  }
  if (page.endnotes) {
    if (page.endnotes.separator) collectBlockDrawings(page.endnotes.separator.fragments, out);
    if (page.endnotes.continuationNotice)
      collectBlockDrawings(page.endnotes.continuationNotice.fragments, out);
    for (let i = 0; i < page.endnotes.notes.length; i += 1) {
      collectBlockDrawings(page.endnotes.notes[i]!.fragments, out);
    }
  }
  const result = out.length === 0 ? EMPTY_DRAWINGS : Object.freeze(out);
  pageDrawingsCache.set(page, result);
  return result;
}

/**
 * Chart warnings per page. A page past this many omitted charts gets one more warning that
 * counts the rest, so a long chart appendix cannot flood the warning list.
 */
export const MAX_CHART_WARNINGS_PER_PAGE = 5;

/** Why Markdown leaves out one chart, as a sentence. */
function chartOmission(drawing: Drawing, media: MediaRendering | undefined): string {
  const chart = drawing.chart!;
  const name = chart.title ? `The chart "${chart.title}"` : 'A chart';
  const resource = exportedResource(drawing);
  if (!media && resource) {
    return `${name} is omitted from Markdown because image export is off.`;
  }
  if (!resource) {
    return chart.shownAs === 'fallback'
      ? `${name} is omitted from Markdown because its saved fallback is not a picture.`
      : `${name} is omitted from Markdown because it has no saved fallback picture.`;
  }
  if (resource.kind !== 'ready') {
    return `${name} is omitted from Markdown because its saved fallback picture could not be read (${resource.kind}).`;
  }
  return `${name} is omitted from Markdown.`;
}

export function markdownWarnings(
  layout: ExportSemanticLayout,
  media?: MediaRendering
): MarkdownWarning[] {
  // Markdown has no line ends, so a missing hyphenation pattern does not change it.
  const warnings: MarkdownWarning[] =
    layout.contentWarnings
      ?.filter((warning) => warning.code !== 'hyphenation-patterns-unavailable')
      .map((warning) =>
        Object.freeze({
          code:
            warning.code === 'legacy-textbox'
              ? ('omitted-textbox' as const)
              : warning.code === 'legacy-drawing'
                ? ('omitted-drawing' as const)
                : ('content-scan-limit' as const),
          partName: warning.partName,
          message:
            warning.code === 'legacy-textbox'
              ? `Legacy text box content in ${warning.partName} may be omitted from Markdown.`
              : warning.code === 'legacy-drawing'
                ? media
                  ? `Some legacy drawing content in ${warning.partName} could not be represented by layout and may be omitted from Markdown.`
                  : `Legacy images or shapes in ${warning.partName} are omitted from Markdown and may affect page breaks.`
                : `Content checks stopped at the scan limit in ${warning.partName}.`,
        })
      ) ?? [];
  const warned = new Set<string>();
  const chartsByPage = new Map<number, number>();
  const pages = layout.pages;
  for (let p = 0; p < pages.length; p += 1) {
    const page = pages[p]!;
    const drawings = pageNonTextboxDrawings(page);
    if (drawings.length === 0) continue;
    for (let d = 0; d < drawings.length; d += 1) {
      const drawing = drawings[d]!;
      // A hidden record (an MC wrap footprint) has no content to omit.
      if (drawing.accessibility.hidden || media?.represented.has(drawingKey(drawing))) continue;
      const textbox = isTextbox(drawing);
      const code = textbox ? 'omitted-textbox' : 'omitted-drawing';
      // Each omitted chart gets its own warning that says why, up to a cap per page.
      const chart = textbox ? undefined : drawing.chart;
      const key = chart ? `${page.index}:chart:${drawing.drawingNodeId}` : `${page.index}:${code}`;
      if (warned.has(key)) continue;
      warned.add(key);
      if (chart) {
        const count = (chartsByPage.get(page.index) ?? 0) + 1;
        chartsByPage.set(page.index, count);
        if (count > MAX_CHART_WARNINGS_PER_PAGE) continue;
      }
      warnings.push(
        Object.freeze({
          code,
          message: chart
            ? chartOmission(drawing, media)
            : textbox
              ? 'Text box content is omitted from Markdown.'
              : 'Images and shapes are omitted from Markdown.',
          pageNumber: page.index + 1,
        })
      );
    }
  }
  for (const [pageIndex, count] of chartsByPage) {
    const rest = count - MAX_CHART_WARNINGS_PER_PAGE;
    if (rest <= 0) continue;
    warnings.push(
      Object.freeze({
        code: 'omitted-drawing' as const,
        message: `${rest} more ${rest === 1 ? 'chart is' : 'charts are'} omitted from Markdown on this page.`,
        pageNumber: pageIndex + 1,
      })
    );
  }
  return warnings.concat(media?.warnings ?? []);
}
