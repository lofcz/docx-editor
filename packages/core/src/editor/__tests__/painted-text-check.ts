// The guard of "what you see is what is stored": on every built page, the painted text of each
// line is the text of the layout, and the text of the layout is the text of the document.
//
// Sheets are found by `data-page-index` and lines by `data-line-id`, never by their place.

import { waitingPagesOf } from '../../output/semantic-paint-retained.ts';
import { paragraphFragmentsOfBlocks } from '../../layout/semantic-records.ts';
import type { LineRecord, PageRecord, SemanticLayout } from '../../layout/semantic-records.ts';
import { partOfNodeId } from '../surface-scope.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import type { PaginatedSurface } from '../paginated-surface.ts';

/** Letters and digits: spaces, breaks and marks have paint of their own. */
const words = (text: string): string => text.replace(/[^\p{L}\p{N}]/gu, '');

/** Text that comes from the document as it is, not from a field, a mark or a projection. */
const isStored = (span: LineRecord['spans'][number]): boolean =>
  !span.projected &&
  !span.fieldAtom &&
  !span.unsupported &&
  !span.noteSeparator &&
  !span.equation &&
  span.text.length === span.range.end - span.range.start;

const linesOf = (page: Pick<PageRecord, 'fragments' | 'footnotes' | 'endnotes'>): LineRecord[] =>
  [
    ...paragraphFragmentsOfBlocks(page.fragments, true),
    ...[page.footnotes, page.endnotes].flatMap((area) =>
      (area?.notes ?? []).flatMap((note) => paragraphFragmentsOfBlocks(note.fragments, true))
    ),
  ].flatMap((paragraph) => paragraph.lines);

export interface PaintedTextCheck {
  /** The first line that is wrong, in words, or null. */
  readonly difference: string | null;
  /** Lines compared, so that a test can see that the check read something. */
  readonly lines: number;
}

/** Compare the built pages of `surface` in `container` with `layout`, by default the one on screen. */
export function checkPaintedText(
  surface: PaginatedSurface,
  container: HTMLElement,
  layout: SemanticLayout = surface.publishedLayout()
): PaintedTextCheck {
  let lines = 0;
  const texts = new Map<string, string>();
  const stored = (paragraphId: string): string => {
    let text = texts.get(paragraphId);
    if (text === undefined) {
      const part = partOfNodeId(surface.session, paragraphId) ?? surface.session.part();
      texts.set(paragraphId, (text = paragraphTextOf(part, paragraphId) ?? ''));
    }
    return text;
  };
  const built = '[data-page-index][data-materialized="true"]';
  const layer = container.querySelector('.docx-pages');
  const waiting = layer ? waitingPagesOf(layer) : undefined;
  for (const sheet of container.querySelectorAll<HTMLElement>(built)) {
    const at = Number(sheet.dataset.pageIndex);
    const page = layout.pages[at];
    if (!page) return { difference: `page ${at} is painted and not in the layout`, lines };
    // A sheet can be built in steps, or wait for the reader. What is in view of it is right.
    const fragments = waiting?.has(at) ? inView(sheet, page) : page.fragments;
    for (const line of linesOf({ ...page, fragments })) {
      const wanted = line.spans.filter(isStored);
      const where = `page ${at}, line ${line.id}`;
      for (const { text, range } of wanted) {
        const inStore = stored(range.paragraphId).slice(range.start, range.end);
        if (words(inStore) !== words(text))
          return { difference: `${where}: layout "${text}", document "${inStore}"`, lines };
      }
      const painted = sheet.querySelector(`[data-line-id="${CSS.escape(line.id)}"]`);
      const shown = words(painted?.textContent ?? '');
      const text = words(wanted.map((span) => span.text).join(''));
      // A field, a marker or a hyphen in the line adds text of its own.
      const same = wanted.length === line.spans.length ? shown === text : contains(shown, text);
      if (!same) return { difference: `${where}: painted "${shown}", layout "${text}"`, lines };
      lines += 1;
    }
  }
  return { difference: null, lines };
}

/** The blocks of a page on the screen, by the places that the surface wrote. */
function inView(sheet: HTMLElement, page: PageRecord): PageRecord['fragments'] {
  const scroller = sheet.closest<HTMLElement>('.docx-editor__scroll-container');
  if (!scroller) return page.fragments;
  const scale = parseFloat(sheet.style.height) / page.box.height;
  const top =
    parseFloat(sheet.style.top) + (page.contentBox.y - page.box.y) * scale - scroller.scrollTop;
  return page.fragments.filter(
    ({ box }) =>
      top + box.y * scale < scroller.clientHeight && top + (box.y + box.height) * scale > 0
  );
}

/** Whether `text` can be read in `shown` in order, with other characters between. */
function contains(shown: string, text: string): boolean {
  let at = 0;
  for (const letter of shown) if (letter === text[at]) at += 1;
  return at >= text.length;
}
