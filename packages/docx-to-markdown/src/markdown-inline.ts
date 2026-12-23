import {
  revisionsAreDeletion,
  type SemanticLayout,
  type StyleSpanRecord,
  type InlineDrawingRecord,
} from '@docx-editor.dev/core/layout';
import {
  concatMarkdown,
  EMPTY_MAPPED_MARKDOWN,
  literalMarkdown,
  wrapMarkdown,
  type MappedMarkdown,
  type MarkdownSourceSlice,
} from './markdown-source-map.ts';

// `code` is always innermost and literal: its content is never escaped and it opens with a
// content-dependent backtick fence rather than a fixed delimiter.
type MarkdownInlineStyle =
  | 'underline'
  | 'superscript'
  | 'subscript'
  | 'strike'
  | 'italic'
  | 'bold'
  | 'code'
  | 'codeHtml';

export interface MarkdownTextToken {
  readonly span: StyleSpanRecord;
  readonly paragraphId: string;
  readonly sourceText: string;
  readonly sourceOffset?: number;
  readonly exact?: boolean;
}

type MarkdownInlineChunk =
  | {
      readonly kind: 'text';
      readonly sourceText: string;
      readonly styles: readonly MarkdownInlineStyle[];
      readonly semanticStyles: readonly MarkdownInlineStyle[];
      readonly paragraphId: string;
      readonly sourceStart: number;
      readonly sourceEnd: number;
      readonly exact: boolean;
    }
  | { readonly kind: 'boundary'; readonly value: MappedMarkdown };

interface MarkdownInlineContext {
  readonly tableCell: boolean;
  readonly hardBreakHtml?: boolean;
  /** A Markdown heading already communicates uniform bold emphasis. */
  readonly suppressBold?: boolean;
  /** The style of the heading is italic, so the emphasis is not part of its text. */
  readonly suppressItalic?: boolean;
  /** Write a run's own underline as `<u>`. */
  readonly underlineTags?: boolean;
  /** Write a run's own raised or lowered text as `<sup>` or `<sub>`. */
  readonly scriptTags?: boolean;
  readonly displayMode: SemanticLayout['displayMode'];
  readonly sourceScope: string;
  readonly sourceCapture?: MarkdownSourceCapture;
  /** Character style IDs whose runs project as code spans. */
  readonly codeCharacterStyles?: ReadonlySet<string>;
  readonly inlineControlRanges?: ReadonlyMap<
    string,
    readonly { readonly start: number; readonly end: number }[]
  >;
}

export interface MarkdownSourceCapture {
  /** Capture all text with enough sparse boundaries to resolve ordinary native positions. */
  readonly allSources?: boolean;
  /** Scopes whose cross-paragraph occurrences require every paragraph's source slices. */
  readonly allSourceScopes: ReadonlySet<string>;
  /** Sorted source boundaries needed for each reviewed paragraph. */
  readonly offsetsBySource: ReadonlyMap<string, readonly number[]>;
}

export function markdownSourceCaptureKey(sourceScope: string, paragraphId: string): string {
  return `${sourceScope}\0${paragraphId}`;
}

const MARKDOWN_PUNCTUATION = new Set('\\`*{}[]()#+-.!_|~=');
const EMPTY_REQUESTED_BOUNDARIES: ReadonlySet<number> = new Set();
const ESCAPE_ASCII_TABLE = new Uint8Array(128);
for (const ch of '\\`*{}[]()#+-.!_|~=&<>:\r\n\f\t') {
  ESCAPE_ASCII_TABLE[ch.charCodeAt(0)] = 1;
}
const MARKDOWN_UNICODE_PUNCTUATION = /[\p{P}\p{S}]/u;
const WORD_CHARACTER = /[\p{L}\p{N}]/u;

/** What stands beside a run in its paragraph. */
interface Adjacent {
  readonly before?: string;
  readonly after?: string;
  /** The spaces and breaks before the run, or after it, up to the text of another run. */
  readonly lead?: string;
  readonly trail?: string;
}

const LINE_BREAK = /[\r\n\f]/;
const SPACE = /[ \t\r\n\f]/;

/** Whether a blank line stands on that side of a break, with text of the paragraph beyond it. */
function besideBreak(value: string, at: number, step: 1 | -1, beyond = ''): 'blank' | 'text' | 'end' {
  let blank = false;
  for (const [text, from] of [
    [value, step > 0 ? at : at - 1],
    [beyond, step > 0 ? 0 : beyond.length - 1],
  ] as const)
    for (let index = from; index >= 0 && index < text.length; index += step) {
      const character = text[index]!;
      if (LINE_BREAK.test(character)) blank = true;
      else if (!SPACE.test(character)) return blank ? 'blank' : 'text';
    }
  return 'end';
}

/** A blank line between two texts would end the paragraph in Markdown, so its breaks are tags. */
function lineBreak(
  value: string,
  start: number,
  end: number,
  tableCell: boolean,
  adjacent: Adjacent
): string {
  if (tableCell) return '<br>';
  const before = besideBreak(value, start, -1, adjacent.lead),
    after = besideBreak(value, end, 1, adjacent.trail);
  return before !== 'end' && after !== 'end' && (before === 'blank' || after === 'blank')
    ? '<br>'
    : '  \n';
}

/** GitHub's Markdown makes a link of a written address, backslashes included, unless its colon is escaped. */
function startsAddress(value: string, colon: number): boolean {
  return value.startsWith('//', colon + 1) && /https?$/i.test(value.slice(Math.max(0, colon - 5), colon));
}

function isInWordHyphen(
  value: string,
  index: number,
  adjacent: Adjacent
): boolean {
  if (value[index] !== '-') return false;
  const before = index > 0 ? sourceEdge(value.slice(0, index), 'last') : adjacent.before;
  const after =
    index + 1 < value.length ? sourceEdge(value.slice(index + 1), 'first') : adjacent.after;
  return (
    before !== undefined &&
    after !== undefined &&
    WORD_CHARACTER.test(before) &&
    WORD_CHARACTER.test(after)
  );
}

function assertNever(value: never): never {
  throw new TypeError(`Unsupported Markdown inline style: ${String(value)}`);
}

/** Escape every file-derived character that can open Markdown or raw HTML. */
export function escapeText(value: string, tableCell = false): string {
  return escapedText(value, tableCell).markdown;
}

function escapedText(
  value: string,
  tableCell: boolean,
  requestedBoundaries: ReadonlySet<number> = EMPTY_REQUESTED_BOUNDARIES,
  adjacent: Adjacent = {},
  complete = false,
  literal = false
): { readonly markdown: string; readonly boundaries: ReadonlyMap<number, number> } {
  const len = value.length;
  const hasRequested = requestedBoundaries.size > 0;
  if (literal) {
    // Code span content is copied verbatim, so every native offset is its own Markdown offset.
    const boundaries = new Map<number, number>();
    if (hasRequested) {
      for (const offset of requestedBoundaries) {
        if (offset >= 0 && offset <= len) boundaries.set(offset, offset);
      }
    }
    return { markdown: value, boundaries };
  }
  // Fast scan to first escapable character. Plain prose runs without punctuation or HTML
  // characters return `value` directly with zero character-by-character concatenation.
  let firstSpecial = 0;
  while (firstSpecial < len) {
    const code = value.charCodeAt(firstSpecial);
    if (code < 128 && ESCAPE_ASCII_TABLE[code] === 1) break;
    firstSpecial += 1;
  }
  const boundaries = new Map<number, number>();
  if (firstSpecial === len) {
    if (hasRequested) {
      for (const offset of requestedBoundaries) {
        if (offset >= 0 && offset <= len) boundaries.set(offset, offset);
      }
    }
    return { markdown: value, boundaries };
  }
  let markdown = firstSpecial > 0 ? value.slice(0, firstSpecial) : '';
  if (hasRequested) {
    for (const offset of requestedBoundaries) {
      if (offset >= 0 && offset <= firstSpecial) boundaries.set(offset, offset);
    }
  }
  const record = (offset: number): void => {
    if (hasRequested && requestedBoundaries.has(offset)) boundaries.set(offset, markdown.length);
  };
  let index = firstSpecial;
  while (index < len) {
    const code = value.charCodeAt(index);
    if (code >= 128 || ESCAPE_ASCII_TABLE[code] === 0) {
      const safeStart = index;
      const mdStart = markdown.length;
      index += 1;
      while (index < len) {
        const nextCode = value.charCodeAt(index);
        if (nextCode < 128 && ESCAPE_ASCII_TABLE[nextCode] === 1) break;
        index += 1;
      }
      markdown += value.slice(safeStart, index);
      if (hasRequested) {
        for (const offset of requestedBoundaries) {
          if (offset > safeStart && offset <= index) {
            boundaries.set(offset, mdStart + (offset - safeStart));
          }
        }
      }
      continue;
    }
    const sourceStart = index;
    const markdownStart = markdown.length;
    const character = value[index]!;
    if (character === '\r' && value[index + 1] === '\n') {
      if (complete) boundaries.set(index, markdown.length);
      markdown += lineBreak(value, index, index + 2, tableCell, adjacent);
      index += 1;
      if (complete) boundaries.set(index, markdown.length);
      record(index);
      index += 1;
      if (complete) boundaries.set(index, markdown.length);
      record(index);
      continue;
    }
    if (character === '\r' || character === '\n' || character === '\f') {
      markdown += lineBreak(value, index, index + 1, tableCell, adjacent);
    } else if (character === '&') {
      markdown += '&amp;';
    } else if (character === '<') {
      markdown += '&lt;';
    } else if (character === '>') {
      markdown += '&gt;';
    } else if (character === '\t') {
      markdown += ' ';
    } else if (character === ':' && startsAddress(value, index)) {
      markdown += '\\:';
    } else {
      if (MARKDOWN_PUNCTUATION.has(character) && !isInWordHyphen(value, index, adjacent)) {
        markdown += '\\';
      }
      markdown += character;
    }
    index += 1;
    if (complete && markdown.length - markdownStart !== index - sourceStart) {
      boundaries.set(sourceStart, markdownStart);
      boundaries.set(index, markdown.length);
    }
    record(index);
  }
  return { markdown, boundaries };
}

function escapedTextDirectBoundaries(
  value: string,
  tableCell: boolean,
  adjacent: Adjacent,
  sourceStartOffset: number,
  emitComplete: boolean,
  exact: boolean,
  literal: boolean
): {
  readonly markdown: string;
  readonly boundaries?: readonly {
    readonly sourceOffset: number;
    readonly markdownOffset: number;
  }[];
} {
  const len = value.length;
  if (literal) {
    if (!exact) return { markdown: value };
    return {
      markdown: value,
      boundaries:
        len === 0
          ? [{ sourceOffset: sourceStartOffset, markdownOffset: 0 }]
          : [
              { sourceOffset: sourceStartOffset, markdownOffset: 0 },
              { sourceOffset: sourceStartOffset + len, markdownOffset: len },
            ],
    };
  }
  let firstSpecial = 0;
  while (firstSpecial < len) {
    const code = value.charCodeAt(firstSpecial);
    if (code < 128 && ESCAPE_ASCII_TABLE[code] === 1) break;
    firstSpecial += 1;
  }
  if (firstSpecial === len) {
    if (!exact) return { markdown: value };
    return {
      markdown: value,
      boundaries:
        len === 0
          ? [{ sourceOffset: sourceStartOffset, markdownOffset: 0 }]
          : [
              { sourceOffset: sourceStartOffset, markdownOffset: 0 },
              { sourceOffset: sourceStartOffset + len, markdownOffset: len },
            ],
    };
  }
  let markdown = firstSpecial > 0 ? value.slice(0, firstSpecial) : '';
  const boundaries:
    { readonly sourceOffset: number; readonly markdownOffset: number }[] | undefined = exact
    ? [{ sourceOffset: sourceStartOffset, markdownOffset: 0 }]
    : undefined;
  let lastSourceOffset = 0;
  const pushBoundary = (srcOff: number, mdOff: number): void => {
    if (!boundaries) return;
    if (srcOff === lastSourceOffset) {
      boundaries[boundaries.length - 1] = {
        sourceOffset: sourceStartOffset + srcOff,
        markdownOffset: mdOff,
      };
      return;
    }
    lastSourceOffset = srcOff;
    boundaries.push({ sourceOffset: sourceStartOffset + srcOff, markdownOffset: mdOff });
  };
  let index = firstSpecial;
  while (index < len) {
    const code = value.charCodeAt(index);
    if (code >= 128 || ESCAPE_ASCII_TABLE[code] === 0) {
      const safeStart = index;
      index += 1;
      while (index < len) {
        const nextCode = value.charCodeAt(index);
        if (nextCode < 128 && ESCAPE_ASCII_TABLE[nextCode] === 1) break;
        index += 1;
      }
      markdown += value.slice(safeStart, index);
      continue;
    }
    const sourceStart = index;
    const markdownStart = markdown.length;
    const character = value[index]!;
    if (character === '\r' && value[index + 1] === '\n') {
      if (emitComplete) pushBoundary(index, markdown.length);
      markdown += lineBreak(value, index, index + 2, tableCell, adjacent);
      index += 1;
      if (emitComplete) pushBoundary(index, markdown.length);
      index += 1;
      if (emitComplete) pushBoundary(index, markdown.length);
      continue;
    }
    if (character === '\r' || character === '\n' || character === '\f') {
      markdown += lineBreak(value, index, index + 1, tableCell, adjacent);
    } else if (character === '&') {
      markdown += '&amp;';
    } else if (character === '<') {
      markdown += '&lt;';
    } else if (character === '>') {
      markdown += '&gt;';
    } else if (character === '\t') {
      markdown += ' ';
    } else if (character === ':' && startsAddress(value, index)) {
      markdown += '\\:';
    } else {
      if (MARKDOWN_PUNCTUATION.has(character) && !isInWordHyphen(value, index, adjacent)) {
        markdown += '\\';
      }
      markdown += character;
    }
    index += 1;
    if (emitComplete && markdown.length - markdownStart !== index - sourceStart) {
      pushBoundary(sourceStart, markdownStart);
      pushBoundary(index, markdown.length);
    }
  }
  if (boundaries && lastSourceOffset !== len) {
    boundaries.push({ sourceOffset: sourceStartOffset + len, markdownOffset: markdown.length });
  }
  return { markdown, ...(boundaries ? { boundaries } : {}) };
}

function mappedTextChunk(
  chunk: Extract<MarkdownInlineChunk, { kind: 'text' }>,
  tableCell: boolean,
  capture: MarkdownSourceCapture | undefined,
  sourceScope: string,
  adjacent: Adjacent = {}
): MappedMarkdown {
  const requested = capture?.offsetsBySource.get(
    markdownSourceCaptureKey(sourceScope, chunk.paragraphId)
  );
  if (
    !capture ||
    (!capture.allSources && !capture.allSourceScopes.has(sourceScope) && !requested)
  ) {
    return literalMarkdown(
      isCodeChunk(chunk)
        ? chunk.sourceText
        : escapedText(chunk.sourceText, tableCell, EMPTY_REQUESTED_BOUNDARIES, adjacent).markdown
    );
  }
  // Fast path: when no specific review offsets are requested for this paragraph (99%+ of runs),
  // emit sorted boundaries directly without allocating a Set, Map, or sort buffer.
  if (!requested || requested.length === 0) {
    const direct = escapedTextDirectBoundaries(
      chunk.sourceText,
      tableCell,
      adjacent,
      chunk.sourceStart,
      Boolean(capture.allSources && chunk.exact),
      chunk.exact,
      isCodeChunk(chunk)
    );
    const source: MarkdownSourceSlice = {
      sourceScope,
      paragraphId: chunk.paragraphId,
      sourceStart: chunk.sourceStart,
      sourceEnd: chunk.sourceEnd,
      markdownStart: 0,
      markdownEnd: direct.markdown.length,
      ...(direct.boundaries ? { markdownBoundaries: direct.boundaries } : {}),
      exact: chunk.exact,
      ...(capture.allSources ? { completeBoundaries: true } : {}),
    };
    return { markdown: direct.markdown, sources: [source] };
  }
  const relativeBoundaries = new Set<number>([0, chunk.sourceText.length]);
  if (chunk.exact) {
    let low = 0;
    let high = requested.length;
    while (low < high) {
      const middle = (low + high) >>> 1;
      if (requested[middle]! < chunk.sourceStart) low = middle + 1;
      else high = middle;
    }
    for (let index = low; index < requested.length; index += 1) {
      const offset = requested[index]!;
      if (offset > chunk.sourceEnd) break;
      relativeBoundaries.add(offset - chunk.sourceStart);
    }
  }
  const escaped = escapedText(
    chunk.sourceText,
    tableCell,
    relativeBoundaries,
    adjacent,
    capture.allSources && chunk.exact,
    isCodeChunk(chunk)
  );
  const markdownBoundaries = chunk.exact
    ? [...escaped.boundaries]
        .sort(([left], [right]) => left - right)
        .map(([sourceOffset, markdownOffset]) => ({
          sourceOffset: chunk.sourceStart + sourceOffset,
          markdownOffset,
        }))
    : undefined;
  const source: MarkdownSourceSlice = {
    sourceScope,
    paragraphId: chunk.paragraphId,
    sourceStart: chunk.sourceStart,
    sourceEnd: chunk.sourceEnd,
    markdownStart: 0,
    markdownEnd: escaped.markdown.length,
    ...(markdownBoundaries ? { markdownBoundaries } : {}),
    exact: chunk.exact,
    ...(capture.allSources ? { completeBoundaries: true } : {}),
  };
  return { markdown: escaped.markdown, sources: [source] };
}

function markdownInlineStyles(
  span: StyleSpanRecord,
  context: MarkdownInlineContext
): readonly MarkdownInlineStyle[] {
  const deleted =
    context.displayMode === 'all-markup' &&
    span.revisions !== undefined &&
    revisionsAreDeletion(span.revisions);
  // Strike stays innermost. GFM refuses an intraword `~~` opener immediately before another
  // delimiter, while `*~~text~~*` and `**~~text~~**` remain valid in every transition direction.
  return [
    ...(context.underlineTags && isUnderlinedByRun(span) ? (['underline'] as const) : []),
    ...(context.scriptTags ? scriptOfRun(span) : []),
    ...(span.style.italic && !context.suppressItalic ? (['italic'] as const) : []),
    ...(span.style.bold && !context.suppressBold ? (['bold'] as const) : []),
    ...(span.style.strike || span.style.doubleStrike || deleted ? (['strike'] as const) : []),
    ...(isCodeSpan(span, context) ? (['code'] as const) : []),
  ];
}

/** The run underlines its text itself. The look of a link or of a style is not a mark. */
function isUnderlinedByRun(span: StyleSpanRecord): boolean {
  return (
    span.style.underline !== null &&
    span.link === undefined &&
    span.props.some((property) => property.localName === 'u')
  );
}

/** The run raises or lowers its text itself, as in an exponent or a formula. */
function scriptOfRun(span: StyleSpanRecord): readonly ('superscript' | 'subscript')[] {
  const place = span.style.verticalAlign;
  return place !== 'baseline' && span.props.some((property) => property.localName === 'vertAlign')
    ? [place]
    : [];
}

/** An explicit application code identity: the run's own `w:rStyle`, never its font. */
function isCodeSpan(span: StyleSpanRecord, context: MarkdownInlineContext): boolean {
  const styles = context.codeCharacterStyles;
  if (!styles || styles.size === 0 || span.equation !== undefined) return false;
  const props = span.props;
  for (let i = 0; i < props.length; i += 1) {
    const property = props[i]!;
    if (property.localName === 'rStyle') {
      const styleId = property.attributes?.val;
      return typeof styleId === 'string' && styles.has(styleId);
    }
  }
  return false;
}

function isCodeChunk(chunk: MarkdownInlineChunk | undefined): boolean {
  return chunk?.kind === 'text' && chunk.styles[chunk.styles.length - 1] === 'code';
}

/** The first or last character a reader sees for a chunk; a code span shows its fence. */
function visibleEdge(chunk: MarkdownInlineChunk, edge: 'first' | 'last'): string | undefined {
  if (chunk.kind !== 'text') return sourceEdge(chunk.value.markdown, edge);
  return isCodeChunk(chunk) ? '`' : sourceEdge(chunk.sourceText, edge);
}

/** Styles that use flanking delimiters or tags; code spans have no flanking rules. */
function delimitedStyles(styles: readonly MarkdownInlineStyle[]): readonly MarkdownInlineStyle[] {
  return styles[styles.length - 1] === 'code' ? styles.slice(0, -1) : styles;
}

/**
 * CommonMark code span delimiters for one contiguous code group.
 *
 * The fence is the shortest backtick string whose length occurs nowhere inside the content.
 * One space pads both sides when the content touches a backtick, or when it begins and ends
 * with a space without being all spaces, because a parser strips exactly one such pair.
 */
function codeSpanDelimiters(content: string): { readonly open: string; readonly close: string } {
  const lengths = new Set<number>();
  for (const match of content.matchAll(/`+/gu)) lengths.add(match[0].length);
  let length = 1;
  while (lengths.has(length)) length += 1;
  const fence = '`'.repeat(length);
  const pad =
    content.startsWith('`') ||
    content.endsWith('`') ||
    (content.length > 1 &&
      content.startsWith(' ') &&
      content.endsWith(' ') &&
      /[^ ]/u.test(content))
      ? ' '
      : '';
  return { open: fence + pad, close: pad + fence };
}

/** Content of the code group starting at `index`: following chunks with identical styles. */
function codeGroupContent(
  chunks: readonly MarkdownInlineChunk[],
  index: number,
  end = chunks.length
): string {
  const first = chunks[index];
  if (first?.kind !== 'text') return '';
  let content = '';
  for (let at = index; at < end; at += 1) {
    const chunk = chunks[at];
    if (chunk?.kind !== 'text' || !sameInlineStyles(chunk.styles, first.styles)) break;
    content += chunk.sourceText;
  }
  return content;
}

function sameInlineStyles(
  left: readonly MarkdownInlineStyle[],
  right: readonly MarkdownInlineStyle[]
): boolean {
  return left.length === right.length && left.every((style, index) => style === right[index]);
}

function isBridgeableWhitespace(value: string): boolean {
  return value.length > 0 && /^[ \t]+$/u.test(value);
}

/**
 * Documents commonly divide a visually continuous phrase into one run per word. `writeText`
 * keeps leading and trailing whitespace outside delimiters so an isolated run always produces valid
 * Markdown. When whitespace is surrounded by matching styled runs in the same paragraph, it is
 * safe—and materially cleaner—to retain that style across the run boundary.
 */
function bridgeMatchingStylesAcrossWhitespace(
  chunks: readonly MarkdownInlineChunk[]
): readonly MarkdownInlineChunk[] {
  let bridged: MarkdownInlineChunk[] | null = null;
  let index = 0;
  while (index < chunks.length) {
    const chunk = chunks[index];
    if (
      chunk?.kind !== 'text' ||
      chunk.styles.length > 0 ||
      !isBridgeableWhitespace(chunk.sourceText)
    ) {
      index += 1;
      continue;
    }
    const start = index;
    let matchingWhitespaceStyles = true;
    while (index < chunks.length) {
      const candidate = chunks[index];
      if (
        candidate?.kind !== 'text' ||
        candidate.styles.length > 0 ||
        candidate.paragraphId !== chunk.paragraphId ||
        !isBridgeableWhitespace(candidate.sourceText)
      ) {
        break;
      }
      if (!sameInlineStyles(candidate.semanticStyles, chunk.semanticStyles)) {
        matchingWhitespaceStyles = false;
      }
      index += 1;
    }
    const previous = chunks[start - 1];
    const next = chunks[index];
    if (
      previous?.kind !== 'text' ||
      next?.kind !== 'text' ||
      previous.paragraphId !== chunk.paragraphId ||
      next.paragraphId !== chunk.paragraphId ||
      !matchingWhitespaceStyles ||
      delimitedStyles(previous.styles).length === 0 ||
      !sameInlineStyles(chunk.semanticStyles, delimitedStyles(previous.styles)) ||
      !sameInlineStyles(delimitedStyles(previous.styles), delimitedStyles(next.styles))
    ) {
      continue;
    }
    bridged ??= chunks.slice();
    const styles = delimitedStyles(previous.styles);
    for (let whitespace = start; whitespace < index; whitespace += 1) {
      const candidate = chunks[whitespace];
      if (candidate?.kind === 'text') bridged[whitespace] = { ...candidate, styles };
    }
  }
  return bridged ?? chunks;
}

function markdownStyleDelimiter(style: MarkdownInlineStyle, edge: 'open' | 'close'): string {
  switch (style) {
    case 'underline':
      return edge === 'open' ? '<u>' : '</u>';
    case 'superscript':
      return edge === 'open' ? '<sup>' : '</sup>';
    case 'subscript':
      return edge === 'open' ? '<sub>' : '</sub>';
    case 'strike':
      return '~~';
    case 'italic':
      return '*';
    case 'bold':
      return '**';
    case 'code':
      throw new TypeError('Code span delimiters depend on their content');
    case 'codeHtml':
      throw new TypeError('Structured code uses an HTML inline island');
    default:
      return assertNever(style);
  }
}

function markdownStyleTag(style: MarkdownInlineStyle): string {
  switch (style) {
    case 'underline':
      return 'u';
    case 'superscript':
      return 'sup';
    case 'subscript':
      return 'sub';
    case 'strike':
      return 'del';
    case 'italic':
      return 'em';
    case 'bold':
      return 'strong';
    case 'code':
      throw new TypeError('Code spans keep backtick syntax inside HTML islands');
    case 'codeHtml':
      return 'code';
    default:
      return assertNever(style);
  }
}

function sharedStylePrefix(
  left: readonly MarkdownInlineStyle[],
  right: readonly MarkdownInlineStyle[]
): number {
  let retained = 0;
  while (retained < left.length && retained < right.length && left[retained] === right[retained]) {
    retained += 1;
  }
  return retained;
}

function sourceEdge(value: string, edge: 'first' | 'last'): string | undefined {
  if (value.length === 0) return undefined;
  if (edge === 'first') return String.fromCodePoint(value.codePointAt(0)!);
  const last = value.length - 1;
  const lastCodeUnit = value.charCodeAt(last);
  const previousCodeUnit = last > 0 ? value.charCodeAt(last - 1) : 0;
  const startsSurrogatePair =
    lastCodeUnit >= 0xdc00 &&
    lastCodeUnit <= 0xdfff &&
    previousCodeUnit >= 0xd800 &&
    previousCodeUnit <= 0xdbff;
  return value.slice(startsSurrogatePair ? last - 1 : last);
}

const EMPTY_ADJACENT: Adjacent = Object.freeze({});

function chunkAdjacency(
  chunks: readonly MarkdownInlineChunk[],
  index: number
): Adjacent {
  const current = chunks[index];
  if (current?.kind !== 'text') return EMPTY_ADJACENT;
  const breaks = LINE_BREAK.test(current.sourceText);
  if (!breaks && current.sourceText.indexOf('-') < 0) return EMPTY_ADJACENT;
  const previous = chunks[index - 1];
  const next = chunks[index + 1];
  const spaces = (step: 1 | -1): string => {
    let text = '';
    for (let at = index + step; ; at += step) {
      const chunk = chunks[at];
      if (!chunk) return text;
      // Anything but text, such as an equation, stands in the line like a word.
      const own = chunk.kind === 'text' ? chunk.sourceText : '\ufffc';
      text = step > 0 ? text + own : own + text;
      if (/[^ \t\r\n\f]/.test(own)) return text;
    }
  };
  return {
    ...(breaks ? { lead: spaces(-1), trail: spaces(1) } : {}),
    ...(previous?.kind === 'text' && previous.paragraphId === current.paragraphId
      ? { before: sourceEdge(previous.sourceText, 'last') }
      : {}),
    ...(next?.kind === 'text' && next.paragraphId === current.paragraphId
      ? { after: sourceEdge(next.sourceText, 'first') }
      : {}),
  };
}

/**
 * A delimiter between punctuation inside and a letter outside neither opens nor closes. Next to
 * outside punctuation it does, except where another delimiter stands at the same place.
 */
function touchesPunctuation(
  inside: string | undefined,
  outside: string | undefined,
  islandEdge: boolean
): boolean {
  return (
    !!inside &&
    !!outside &&
    MARKDOWN_UNICODE_PUNCTUATION.test(inside) &&
    !/\s/u.test(outside) &&
    !(islandEdge && MARKDOWN_UNICODE_PUNCTUATION.test(outside))
  );
}

function inlineIslandNeedsHtml(
  chunks: readonly MarkdownInlineChunk[],
  start: number,
  end: number
): boolean {
  for (let index = start; index < end; index += 1) {
    const chunk = chunks[index]!;
    if (chunk.kind !== 'text') continue;
    if (chunk.styles.includes('codeHtml')) return true;
    const previous = chunks[index - 1];
    const next = chunks[index + 1];
    const styles = delimitedStyles(chunk.styles);
    const previousStyles =
      index > start && previous?.kind === 'text' ? delimitedStyles(previous.styles) : ([] as const);
    const nextStyles =
      index + 1 < end && next?.kind === 'text' ? delimitedStyles(next.styles) : ([] as const);
    const opensStyle = sharedStylePrefix(previousStyles, styles) < styles.length;
    const closesStyle = sharedStylePrefix(styles, nextStyles) < styles.length;
    const first = visibleEdge(chunk, 'first');
    const last = visibleEdge(chunk, 'last');
    const before = previous ? visibleEdge(previous, 'last') : undefined;
    const after = next ? visibleEdge(next, 'first') : undefined;
    // Backslash escaping punctuation does not change CommonMark delimiter flanking. Use fixed
    // semantic tags for this island when a delimiter would open or close against that boundary.
    if (opensStyle && touchesPunctuation(first, before, index === start)) return true;
    if (closesStyle && touchesPunctuation(last, after, index + 1 === end)) return true;
  }
  return false;
}

function htmlInlineIsland(
  chunks: readonly MarkdownInlineChunk[],
  start: number,
  end: number,
  tableCell: boolean,
  capture: MarkdownSourceCapture | undefined,
  sourceScope: string
): MappedMarkdown {
  const parts: MappedMarkdown[] = [];
  let openStyles: readonly MarkdownInlineStyle[] = [];
  let codeClose = '';
  const close = (style: MarkdownInlineStyle): string =>
    style === 'code' ? codeClose : `</${markdownStyleTag(style)}>`;
  for (let index = start; index < end; index += 1) {
    const chunk = chunks[index]!;
    if (chunk.kind !== 'text') continue;
    const retained = sharedStylePrefix(openStyles, chunk.styles);
    for (let styleIndex = openStyles.length - 1; styleIndex >= retained; styleIndex -= 1) {
      parts.push(literalMarkdown(close(openStyles[styleIndex]!)));
    }
    for (let styleIndex = retained; styleIndex < chunk.styles.length; styleIndex += 1) {
      const style = chunk.styles[styleIndex]!;
      if (style === 'code') {
        const delimiters = codeSpanDelimiters(codeGroupContent(chunks, index, end));
        codeClose = delimiters.close;
        parts.push(literalMarkdown(delimiters.open));
      } else parts.push(literalMarkdown(`<${markdownStyleTag(style)}>`));
    }
    parts.push(
      mappedTextChunk(chunk, tableCell, capture, sourceScope, chunkAdjacency(chunks, index))
    );
    openStyles = chunk.styles;
  }
  for (let index = openStyles.length - 1; index >= 0; index -= 1) {
    parts.push(literalMarkdown(close(openStyles[index]!)));
  }
  return concatMarkdown(parts);
}

/** Keep delimiter state across run, line, and page-fragment boundaries of one logical paragraph. */
export class MarkdownInlineWriter {
  readonly #context: MarkdownInlineContext;
  readonly #chunks: MarkdownInlineChunk[] = [];

  constructor(context: MarkdownInlineContext) {
    this.#context = context;
  }

  #writeSourceText(
    token: MarkdownTextToken,
    sourceText: string,
    relativeStart: number,
    styles: readonly MarkdownInlineStyle[],
    exact: boolean,
    semanticStyles: readonly MarkdownInlineStyle[] = styles
  ): void {
    if (sourceText.length === 0) return;
    this.#chunks.push({
      kind: 'text',
      sourceText,
      styles,
      semanticStyles,
      paragraphId: token.paragraphId,
      sourceStart: exact
        ? token.span.range.start + (token.sourceOffset ?? 0) + relativeStart
        : token.span.range.start,
      sourceEnd: exact
        ? token.span.range.start + (token.sourceOffset ?? 0) + relativeStart + sourceText.length
        : token.span.range.end,
      exact,
    });
  }

  writeText(token: MarkdownTextToken): void {
    const source = token.sourceText;
    const len = source.length;
    if (len === 0) return;
    const exact =
      token.exact ??
      (token.span.projected !== true &&
        token.span.equation === undefined &&
        len === token.span.range.end - token.span.range.start);
    const nativeStyles = markdownInlineStyles(token.span, this.#context);
    // A content-control projection can replace only its native source span. Backticks
    // would turn that structural replacement into literal text. HTML keeps its ownership.
    const structured =
      nativeStyles.includes('code') &&
      this.#context.inlineControlRanges
        ?.get(token.paragraphId)
        ?.some((range) => token.span.range.start < range.end && token.span.range.end > range.start);
    const styles = structured
      ? nativeStyles.map((style) => (style === 'code' ? ('codeHtml' as const) : style))
      : nativeStyles;
    if (styles[styles.length - 1] === 'code') {
      // Code keeps its own whitespace. A manual break cannot sit inside a code span, so it
      // closes the span and keeps only the surrounding emphasis.
      const outer = styles.slice(0, -1);
      let offset = 0;
      for (const piece of source.split(/(\r\n|[\r\n\f])/u)) {
        this.#writeSourceText(
          token,
          piece,
          offset,
          /^[\r\n\f]/u.test(piece) ? outer : styles,
          exact
        );
        offset += piece.length;
      }
      return;
    }
    const firstCode = source.charCodeAt(0);
    const lastCode = source.charCodeAt(len - 1);
    if (firstCode > 32 && firstCode < 128 && lastCode > 32 && lastCode < 128) {
      this.#writeSourceText(token, source, 0, styles, exact);
      return;
    }
    // `trimStart`/`trimEnd` split on the same `\s` set as `/^(\s*)([\s\S]*?)(\s*)$/`, in
    // linear time. The lazy middle retried the trailing `\s*$` at every inner whitespace
    // run, which is quadratic on a long run that does not reach the end.
    const textStart = len - source.trimStart().length;
    const textEnd = textStart === len ? textStart : source.trimEnd().length;
    if (textStart > 0) {
      this.#writeSourceText(token, source.slice(0, textStart), 0, [], exact, styles);
    }
    if (textEnd > textStart) {
      this.#writeSourceText(
        token,
        textStart === 0 && textEnd === len ? source : source.slice(textStart, textEnd),
        textStart,
        styles,
        exact
      );
    }
    if (textEnd < len) {
      this.#writeSourceText(token, source.slice(textEnd), textEnd, [], exact, styles);
    }
  }

  writeBoundary(markdown: string): void {
    this.writeMappedBoundary(literalMarkdown(markdown));
  }

  writeMappedBoundary(value: MappedMarkdown): void {
    if (value.markdown.length === 0 && value.sources.length === 0) return;
    this.#chunks.push({ kind: 'boundary', value });
  }

  finishMapped(): MappedMarkdown {
    const rawChunks = this.#chunks;
    if (rawChunks.length === 0) return EMPTY_MAPPED_MARKDOWN;
    if (rawChunks.length === 1) {
      const only = rawChunks[0]!;
      if (only.kind === 'boundary') return only.value;
      if (only.styles.length === 0) return this.#mappedSourceChunk(only, 0, rawChunks);
    }
    const chunks = bridgeMatchingStylesAcrossWhitespace(rawChunks);
    const parts: MappedMarkdown[] = [];
    let openStyles: readonly MarkdownInlineStyle[] = [];
    let codeClose = '';
    const transition = (nextStyles: readonly MarkdownInlineStyle[], at = -1): void => {
      const retained = sharedStylePrefix(openStyles, nextStyles);
      for (let index = openStyles.length - 1; index >= retained; index -= 1) {
        const style = openStyles[index]!;
        parts.push(
          literalMarkdown(style === 'code' ? codeClose : markdownStyleDelimiter(style, 'close'))
        );
      }
      for (let index = retained; index < nextStyles.length; index += 1) {
        const style = nextStyles[index]!;
        if (style === 'code') {
          const delimiters = codeSpanDelimiters(codeGroupContent(chunks, at));
          codeClose = delimiters.close;
          parts.push(literalMarkdown(delimiters.open));
        } else parts.push(literalMarkdown(markdownStyleDelimiter(style, 'open')));
      }
      openStyles = nextStyles;
    };
    for (let index = 0; index < chunks.length; index += 1) {
      const chunk = chunks[index]!;
      if (chunk.kind === 'boundary') {
        transition([]);
        parts.push(chunk.value);
        continue;
      }
      if (chunk.styles.length === 0) {
        transition([]);
        parts.push(this.#mappedSourceChunk(chunk, index));
        continue;
      }
      let end = index + 1;
      while (end < chunks.length) {
        const candidate = chunks[end];
        if (candidate?.kind !== 'text' || candidate.styles.length === 0) break;
        end += 1;
      }
      if (inlineIslandNeedsHtml(chunks, index, end)) {
        transition([]);
        parts.push(
          htmlInlineIsland(
            chunks,
            index,
            end,
            this.#context.tableCell || this.#context.hardBreakHtml === true,
            this.#context.sourceCapture,
            this.#context.sourceScope
          )
        );
        index = end - 1;
        continue;
      }
      // The island was checked as a whole, with real neighbouring styles. Re-checking a suffix
      // would treat a retained style as newly opened at a code fence or punctuation.
      for (let at = index; at < end; at += 1) {
        const member = chunks[at] as Extract<MarkdownInlineChunk, { kind: 'text' }>;
        transition(member.styles, at);
        parts.push(this.#mappedSourceChunk(member, at, chunks));
      }
      index = end - 1;
    }
    transition([]);
    return concatMarkdown(parts);
  }

  #mappedSourceChunk(
    chunk: Extract<MarkdownInlineChunk, { kind: 'text' }>,
    index: number,
    chunks: readonly MarkdownInlineChunk[] = this.#chunks
  ): MappedMarkdown {
    const tableCell = this.#context.tableCell || this.#context.hardBreakHtml === true;
    return mappedTextChunk(
      chunk,
      tableCell,
      this.#context.sourceCapture,
      this.#context.sourceScope,
      chunkAdjacency(chunks, index)
    );
  }

  finish(): string {
    return this.finishMapped().markdown;
  }
}

/** Keep structural image syntax inside native run marks, outside its replaceable source range. */
export function styledDrawingMarkdown(
  drawing: InlineDrawingRecord,
  value: MappedMarkdown,
  context: MarkdownInlineContext
): MappedMarkdown {
  if (!drawing.formatting || !value.markdown) return value;
  const { style, props } = drawing.formatting;
  const tags = [
    ...(style.italic && !context.suppressItalic ? ['em'] : []),
    ...(style.bold && !context.suppressBold ? ['strong'] : []),
    ...(style.strike || style.doubleStrike ? ['del'] : []),
    ...(props.some(
      (p) => p.localName === 'rStyle' && context.codeCharacterStyles?.has(p.attributes?.val ?? '')
    )
      ? ['code']
      : []),
  ];
  return wrapMarkdown(
    value,
    tags.map((tag) => `<${tag}>`).join(''),
    [...tags]
      .reverse()
      .map((tag) => `</${tag}>`)
      .join('')
  );
}
