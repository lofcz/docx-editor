import {
  lineSegments,
  type PageRecord,
  type ParagraphFragmentRecord,
  type TableFragmentRecord,
} from '@docx-editor.dev/core/layout';
import { markdownSourceCaptureKey } from './markdown-inline.ts';
import type { TranslationContext } from './markdown-logical.ts';
import type { MappedMarkdown } from './markdown-source-map.ts';

interface ParagraphMemoEntry {
  readonly baseKey: string;
  readonly textStartIdx: number;
  readonly indent: number;
  readonly usesContinuationPrefix: boolean;
  readonly marker: ParagraphFragmentRecord['marker'] | undefined;
  readonly value: MappedMarkdown;
}

interface TableMemoEntry {
  readonly key: string;
  readonly value: MappedMarkdown;
}

interface TableIntrinsicFacts {
  readonly eligible: boolean;
  readonly paragraphIds: readonly string[];
}

interface PageIntrinsicFacts {
  readonly eligible: boolean;
  readonly paragraphIds: readonly string[];
  readonly tableIds: readonly string[];
}

interface PageBodyMemoEntry {
  readonly key: string;
  readonly value: MappedMarkdown;
}

const EMPTY_NOTE_LABELS: ReadonlySet<string> = new Set();
const paragraphHasDynamic = new WeakMap<ParagraphFragmentRecord, boolean>();
const paragraphMemos = new WeakMap<ParagraphFragmentRecord, ParagraphMemoEntry>();
const tableIntrinsicFacts = new WeakMap<TableFragmentRecord, TableIntrinsicFacts>();
const tableMemos = new WeakMap<TableFragmentRecord, TableMemoEntry>();
const pageIntrinsicFacts = new WeakMap<PageRecord, PageIntrinsicFacts>();
const pageBodyMemos = new WeakMap<PageRecord, PageBodyMemoEntry>();
const styleSetTokens = new WeakMap<ReadonlySet<string>, string>();
const paragraphBaseKeys = new WeakMap<TranslationContext, string>();
const tableBaseKeys = new WeakMap<TranslationContext, string>();

function styleSetToken(set: ReadonlySet<string> | undefined): string {
  if (!set || set.size === 0) return '';
  let token = styleSetTokens.get(set);
  if (token === undefined) {
    token = [...set].sort().join('\u001f');
    styleSetTokens.set(set, token);
  }
  return token;
}

function paragraphBaseKeyOf(context: TranslationContext): string {
  let key = paragraphBaseKeys.get(context);
  if (key === undefined) {
    const capture = context.sourceCapture;
    const allSources = capture?.allSources === true;
    const inAllSourceScopes = capture?.allSourceScopes.has(context.sourceScope) === true;
    key =
      `${context.tableCell ? 1 : 0}|${context.displayMode ?? ''}|${context.sourceScope}|` +
      `${allSources ? 1 : 0}|${inAllSourceScopes ? 1 : 0}|${context.underlineTags ? 1 : 0}${context.scriptTags ? 1 : 0}|` +
      `${styleSetToken(context.codeCharacterStyles)}|${styleSetToken(context.horizontalRuleParagraphStyles)}|` +
      `${context.styledEmphasis ? 1 : 0}|${styleSetToken(context.styledBoldParagraphs)}|${styleSetToken(context.styledItalicParagraphs)}`;
    paragraphBaseKeys.set(context, key);
  }
  return key;
}

function tableBaseKeyOf(context: TranslationContext): string {
  let key = tableBaseKeys.get(context);
  if (key === undefined) {
    key = `${context.tableSyntax ?? 'gfm'}|${paragraphBaseKeyOf(context)}`;
    tableBaseKeys.set(context, key);
  }
  return key;
}

function paragraphCarriesDynamicContent(fragment: ParagraphFragmentRecord): boolean {
  let dynamic = paragraphHasDynamic.get(fragment);
  if (dynamic !== undefined) return dynamic;
  dynamic = false;
  for (let l = 0; l < fragment.lines.length && !dynamic; l += 1) {
    const line = fragment.lines[l]!;
    if (line.drawings && line.drawings.length > 0) {
      dynamic = true;
      break;
    }
    const segments = lineSegments(line);
    for (let s = 0; s < segments.length && !dynamic; s += 1) {
      const seg = segments[s]!;
      if (seg.drawings.length > 0) {
        dynamic = true;
        break;
      }
      for (let k = 0; k < seg.spans.length; k += 1) {
        if (seg.spans[k]!.noteNav !== undefined) {
          dynamic = true;
          break;
        }
      }
    }
  }
  paragraphHasDynamic.set(fragment, dynamic);
  return dynamic;
}

function tableFactsOf(fragment: TableFragmentRecord): TableIntrinsicFacts {
  const cached = tableIntrinsicFacts.get(fragment);
  if (cached !== undefined) return cached;
  const paragraphIds: string[] = [];
  let eligible = true;
  for (let r = 0; r < fragment.rows.length && eligible; r += 1) {
    const row = fragment.rows[r]!;
    if (row.isHeaderRepeat) {
      eligible = false;
      break;
    }
    for (let c = 0; c < row.cells.length && eligible; c += 1) {
      const cell = row.cells[c]!;
      for (let b = 0; b < cell.blocks.length; b += 1) {
        const block = cell.blocks[b]!;
        if (block.kind !== 'paragraph' || block.marker !== undefined) {
          eligible = false;
          break;
        }
        if (paragraphCarriesDynamicContent(block)) {
          eligible = false;
          break;
        }
        paragraphIds.push(block.paragraphId);
      }
    }
  }
  const facts: TableIntrinsicFacts = { eligible, paragraphIds };
  tableIntrinsicFacts.set(fragment, facts);
  return facts;
}

/**
 * Memoize single-fragment paragraph Markdown on immutable `ParagraphFragmentRecord` identity.
 *
 * Shares translated Markdown between whole-document `bodyBlocks` and per-page `pageBody`
 * within one export, and across consecutive incremental exports for all unchanged paragraphs.
 * Paragraphs with drawings, note links, anchored drawings, custom review offsets, or inline
 * content controls bypass the memo.
 */
export function memoizedSingleParagraphMarkdown(
  fragment: ParagraphFragmentRecord,
  context: TranslationContext,
  logical: boolean,
  compute: () => MappedMarkdown
): MappedMarkdown {
  if (paragraphCarriesDynamicContent(fragment)) return compute();
  const id = fragment.paragraphId;
  if (context.anchors?.byParagraph.has(id)) return compute();
  if (context.inlineControlRanges?.has(id)) return compute();
  // The next paragraph can change while this record stays the same.
  if (context.nextParagraphRules?.has(id)) return compute();
  const capture = context.sourceCapture;
  if (
    capture &&
    capture.offsetsBySource.size > 0 &&
    capture.offsetsBySource.has(markdownSourceCaptureKey(context.sourceScope, id))
  ) {
    return compute();
  }
  const textStart = context.textStartByParagraphId?.get(id);
  const textStartIdx = textStart?.fragmentIndex ?? -1;
  const marker = fragment.marker ?? context.listMarkerByParagraphId.get(id);
  const indent = context.listIndentByParagraphId.get(id) ?? (marker?.level ?? 0) * 4;
  const continues = fragment.fragmentIndex > (textStart?.fragmentIndex ?? 0);
  const usesContinuationPrefix =
    !logical && !fragment.marker && (continues || marker !== undefined);
  const baseKey = paragraphBaseKeyOf(context);
  const cached = paragraphMemos.get(fragment);
  if (
    cached &&
    cached.baseKey === baseKey &&
    cached.textStartIdx === textStartIdx &&
    cached.indent === indent &&
    cached.usesContinuationPrefix === usesContinuationPrefix &&
    cached.marker === marker
  ) {
    return cached.value;
  }
  const value = compute();
  paragraphMemos.set(fragment, {
    baseKey,
    textStartIdx,
    indent,
    usesContinuationPrefix,
    marker,
    value,
  });
  return value;
}

/**
 * Memoize single-fragment table Markdown on immutable `TableFragmentRecord` identity.
 *
 * Applies only to tables that sit wholly in one fragment (not split across pages) and carry
 * no drawings, note links, list markers, nested tables, anchored drawings, or custom review
 * offsets.
 */
export function memoizedSingleTableMarkdown(
  fragment: TableFragmentRecord,
  context: TranslationContext,
  compute: () => MappedMarkdown
): MappedMarkdown {
  const projection = context.tablesById.get(fragment.tableId);
  if (projection && projection.fragments.length !== 1) return compute();
  const facts = tableFactsOf(fragment);
  if (!facts.eligible) return compute();
  const anchors = context.anchors?.byParagraph;
  const inlineRanges = context.inlineControlRanges;
  const offsetsBySource = context.sourceCapture?.offsetsBySource;
  const textStarts = context.textStartByParagraphId;
  const listMarkers = context.listMarkerByParagraphId;
  const hasAnchors = anchors !== undefined && anchors.size > 0;
  const hasInlineRanges = inlineRanges !== undefined && inlineRanges.size > 0;
  const hasOffsets = offsetsBySource !== undefined && offsetsBySource.size > 0;
  const hasTextStarts = textStarts !== undefined && textStarts.size > 0;
  const hasListMarkers = listMarkers.size > 0;
  if (hasAnchors || hasInlineRanges || hasOffsets || hasTextStarts || hasListMarkers) {
    const scope = context.sourceScope;
    for (let i = 0; i < facts.paragraphIds.length; i += 1) {
      const id = facts.paragraphIds[i]!;
      if (hasAnchors && anchors.has(id)) return compute();
      if (hasInlineRanges && inlineRanges.has(id)) return compute();
      if (hasOffsets && offsetsBySource.has(markdownSourceCaptureKey(scope, id))) return compute();
      if (hasTextStarts && textStarts.has(id)) return compute();
      if (hasListMarkers && listMarkers.has(id)) return compute();
    }
  }
  const key = tableBaseKeyOf(context);
  const cached = tableMemos.get(fragment);
  if (cached && cached.key === key) return cached.value;
  const value = compute();
  tableMemos.set(fragment, { key, value });
  return value;
}

function pageFactsOf(page: PageRecord): PageIntrinsicFacts {
  const cached = pageIntrinsicFacts.get(page);
  if (cached !== undefined) return cached;
  if (page.anchoredDrawings && page.anchoredDrawings.length > 0) {
    const facts: PageIntrinsicFacts = { eligible: false, paragraphIds: [], tableIds: [] };
    pageIntrinsicFacts.set(page, facts);
    return facts;
  }
  const paragraphIds: string[] = [];
  const tableIds: string[] = [];
  let eligible = true;
  const fragments = page.fragments;
  for (let i = 0; i < fragments.length; i += 1) {
    const fragment = fragments[i]!;
    if (fragment.kind === 'paragraph') {
      if (paragraphCarriesDynamicContent(fragment)) {
        eligible = false;
        break;
      }
      paragraphIds.push(fragment.paragraphId);
    } else {
      const tFacts = tableFactsOf(fragment);
      if (!tFacts.eligible) {
        eligible = false;
        break;
      }
      tableIds.push(fragment.tableId);
      for (let j = 0; j < tFacts.paragraphIds.length; j += 1) {
        paragraphIds.push(tFacts.paragraphIds[j]!);
      }
    }
  }
  const facts: PageIntrinsicFacts = eligible
    ? { eligible: true, paragraphIds, tableIds }
    : { eligible: false, paragraphIds: [], tableIds: [] };
  pageIntrinsicFacts.set(page, facts);
  return facts;
}

/**
 * Memoize per-page body Markdown on immutable `PageRecord` identity.
 *
 * Across incremental edits, unchanged pages keep identical `PageRecord` references. Pages
 * without anchored drawings, inline drawings, note links, split tables, inline content
 * controls, custom review offsets, or leading-break text starts return their cached page
 * Markdown in O(1).
 */
export function memoizedPageBodyMarkdown(
  page: PageRecord,
  context: TranslationContext,
  compute: () => { readonly value: MappedMarkdown; readonly noteLabels: ReadonlySet<string> }
): { readonly value: MappedMarkdown; readonly noteLabels: ReadonlySet<string> } {
  const facts = pageFactsOf(page);
  if (!facts.eligible) return compute();
  const tablesById = context.tablesById;
  for (let i = 0; i < facts.tableIds.length; i += 1) {
    const projection = tablesById.get(facts.tableIds[i]!);
    if (projection && projection.fragments.length !== 1) return compute();
  }
  const inlineRanges = context.inlineControlRanges;
  const offsetsBySource = context.sourceCapture?.offsetsBySource;
  const textStarts = context.textStartByParagraphId;
  const hasInlineRanges = inlineRanges !== undefined && inlineRanges.size > 0;
  const hasOffsets = offsetsBySource !== undefined && offsetsBySource.size > 0;
  const hasTextStarts = textStarts !== undefined && textStarts.size > 0;
  if (hasInlineRanges || hasOffsets || hasTextStarts) {
    const scope = context.sourceScope;
    const ids = facts.paragraphIds;
    for (let i = 0; i < ids.length; i += 1) {
      const id = ids[i]!;
      if (hasInlineRanges && inlineRanges.has(id)) return compute();
      if (hasOffsets && offsetsBySource.has(markdownSourceCaptureKey(scope, id))) return compute();
      if (hasTextStarts && textStarts.has(id)) return compute();
    }
  }
  const key = tableBaseKeyOf(context);
  const cached = pageBodyMemos.get(page);
  if (cached && cached.key === key) {
    return { value: cached.value, noteLabels: EMPTY_NOTE_LABELS };
  }
  const result = compute();
  if (result.noteLabels.size === 0) {
    pageBodyMemos.set(page, { key, value: result.value });
  }
  return result;
}
