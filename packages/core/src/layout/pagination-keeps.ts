// Paragraph-level pagination controls: widow/orphan, keep-with-next, keep-lines.
//
// These decide WHERE a paragraph is allowed to cross a page boundary, not how it measures. The
// fill of a column asks here with line counts, without a page, a measurer or a DOM.
//
// All three are style-inheritable, so they are read from the CASCADED paragraph property bag
// (`docDefaults` → `basedOn` chain → style → direct), the same bag `w:pageBreakBefore` and
// `w:spacing` are read from. Reading direct `w:pPr` alone would miss every heading that gets
// its `w:keepNext` from the `Heading 1` style — which is all of them.
//
// Everything here fails OPEN. A keep rule that cannot be honoured places the content anyway:
// a paragraph taller than a page still prints, and a keep chain that already starts its page
// or column stays there rather than being looped over.
//
// Modern-mode table paragraphs also use widow/orphan control when a row crosses pages. The
// table placer decides the cut before publishing lines; exact-height rows still clip.
// Row atomicity is owned by `w:cantSplit`. Chains of kept paragraphs and tables are decided in
// `flow/fill/keep-chain.ts`.

import type { OoxmlProperty } from '@docx-editor.dev/core/store';

/** Minimum lines left on each side of a page break under widow/orphan control. */
const MIN_LINES_EITHER_SIDE = 2;

/**
 * A paragraph's resolved pagination keeps.
 *
 * `widowControl` is the one that matters for every document: ECMA-376 §17.3.1.44 says that
 * when the setting is never specified anywhere in the style hierarchy it is ON, and the
 * usual UI ships it checked. A renderer that treats absence as "off" strands a single line at
 * the top or bottom of a page on documents that never mention the property at all.
 */
export interface ParagraphKeeps {
  /** `w:keepNext` (§17.3.1.15) — stay on the page the FOLLOWING paragraph starts on. */
  readonly keepNext: boolean;
  /** `w:keepLines` (§17.3.1.14) — every line of this paragraph on ONE page. */
  readonly keepLines: boolean;
  /** `w:widowControl` (§17.3.1.44) — never one line alone either side of a page break. */
  readonly widowControl: boolean;
}

/** What a paragraph that states none of the three gets: widow/orphan control ON. */
export const DEFAULT_PARAGRAPH_KEEPS: ParagraphKeeps = Object.freeze({
  keepNext: false,
  keepLines: false,
  widowControl: true,
});

/**
 * `w:val` of an `CT_OnOff` toggle. Absent attribute means true (the element's presence IS
 * the assertion); `0`/`false`/`off` is the explicit negation files contain when a style turns
 * an inherited toggle back off.
 */
function onOff(attributes: Readonly<Record<string, string>> | undefined): boolean {
  const raw = attributes?.val;
  return raw !== '0' && raw !== 'false' && raw !== 'off';
}

/**
 * Resolve the three keeps from cascaded paragraph properties.
 *
 * Last statement wins, which is how the cascade is ordered (`docDefaults` first, direct
 * `w:pPr` last). An explicit `<w:widowControl w:val="0"/>` in a style therefore turns off
 * what `w:docDefaults` asserted, and a direct `<w:widowControl/>` turns it back on.
 */
export function paragraphKeeps(props: readonly OoxmlProperty[]): ParagraphKeeps {
  let keepNext = false;
  let keepLines = false;
  let widowControl = true;
  for (const property of props) {
    switch (property.localName) {
      case 'keepNext':
        keepNext = onOff(property.attributes);
        break;
      case 'keepLines':
        keepLines = onOff(property.attributes);
        break;
      case 'widowControl':
        widowControl = onOff(property.attributes);
        break;
      default:
        break;
    }
  }
  if (!keepNext && !keepLines && widowControl) return DEFAULT_PARAGRAPH_KEEPS;
  return { keepNext, keepLines, widowControl };
}

/**
 * Pull a page break back so it satisfies `w:keepLines` and `w:widowControl`.
 *
 * Returns the line index the break must happen at, never earlier than `fragmentStart` (the
 * first line of the paragraph on the page being cut) and never later than `lineIndex` (the
 * natural break: the first line that does not fit). The caller un-places the lines between
 * the two and re-flows them onto the next page.
 *
 * `w:keepLines` (§17.3.1.14) is all-or-nothing: the break retreats to the start of what this
 * page holds of the paragraph, so the whole thing moves. `w:widowControl` (§17.3.1.44) is
 * arithmetic on the two sides of the cut — at least two lines must remain on the page and at
 * least two must go over, so a break that would strand one line retreats by one line, and a
 * retreat that then strands one line at the bottom retreats again to move the lot.
 *
 * Order matters: the widow test runs first because fixing it can CREATE an orphan (a 3-line
 * paragraph with room for 2 moves entirely), and the orphan test
 * then finishes the job.
 *
 * `aloneOnPage` — the lines from `fragmentStart` are all this page holds — is the fail-open
 * switch. Moving them again lands them on an identical empty page, so the rule would fire
 * forever; the near miss prints instead. A continuous section (w:type, CT_SectType,
 * ECMA-376 Part 1 §17.6.22) starting below earlier content still has a full page to
 * move to. Apply w:widowControl and w:keepLines (CT_OnOff, §17.3.1.44 and §17.3.1.14)
 * to its first paragraph too.
 */
export function adjustedBreakIndex(
  lineIndex: number,
  fragmentStart: number,
  lineCount: number,
  keeps: ParagraphKeeps,
  aloneOnPage: boolean
): number {
  if (lineIndex <= fragmentStart) return lineIndex;

  // keepLines: move everything this page holds of the paragraph. Skipped when it holds
  // nothing else, because the paragraph is simply taller than a page.
  if (keeps.keepLines && !aloneOnPage) return fragmentStart;

  if (!keeps.widowControl || lineCount < MIN_LINES_EITHER_SIDE) return lineIndex;

  let breakAt = lineIndex;
  // Widow: one line of the paragraph would open the next page alone.
  if (lineCount - breakAt < MIN_LINES_EITHER_SIDE) breakAt -= 1;
  // Orphan: one line of the paragraph would close this page alone.
  if (breakAt - fragmentStart === 1) breakAt -= 1;
  if (breakAt < fragmentStart) breakAt = fragmentStart;

  // Retreating to the fragment start on a page the paragraph already owns makes no progress.
  if (breakAt === fragmentStart && aloneOnPage) return lineIndex;
  return breakAt;
}

/** What a keep chain that reaches a table needs of it (`tableKeepOpening`). */
export interface TableKeepOpening {
  /** The table's first row starts a new page, so the chain ends before the table. */
  readonly breaksPage?: boolean;
  /** Header rows and the opening of the body rows. */
  readonly height: number;
  /**
   * Header rows and the body rows, when every body row from the first keeps with the next.
   * The opening of the content after the table joins this height. When nothing can be priced
   * there, {@link height} applies.
   */
  readonly throughHeight?: number;
}

/**
 * Lines a paragraph must place before a page break, given its own keeps.
 *
 * `openingLength` stops at an authored page or column break. Under widow control a
 * paragraph with fewer than four lines cannot split, so its whole opening is returned.
 */
export function shortestOpeningLines(
  lineCount: number,
  openingLength: number,
  keeps: ParagraphKeeps
): number {
  if (keeps.keepLines) return openingLength;
  if (!keeps.widowControl) return Math.min(1, openingLength);
  return lineCount < MIN_LINES_EITHER_SIDE * 2
    ? openingLength
    : Math.min(MIN_LINES_EITHER_SIDE, openingLength);
}
