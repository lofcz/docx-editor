import {
  lineSegments,
  type ParagraphFragmentRecord,
  type TableFragmentRecord,
} from '@docx-editor.dev/core/layout';
import { markdownSourceCaptureKey } from './markdown-inline.ts';
import type { TranslationContext } from './markdown-logical.ts';
import type { MappedMarkdown } from './markdown-source-map.ts';

interface ParagraphMemoEntry {
  readonly key: string;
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

const paragraphHasDynamic = new WeakMap<ParagraphFragmentRecord, boolean>();
const paragraphMemos = new WeakMap<ParagraphFragmentRecord, ParagraphMemoEntry>();
const tableIntrinsicFacts = new WeakMap<TableFragmentRecord, TableIntrinsicFacts>();
const tableMemos = new WeakMap<TableFragmentRecord, TableMemoEntry>();
const styleSetTokens = new WeakMap<ReadonlySet<string>, string>();

function styleSetToken(set: ReadonlySet<string> | undefined): string {
  if (!set || set.size === 0) return '';
  let token = styleSetTokens.get(set);
  if (token === undefined) {
    token = [...set].sort().join('\u001f');
    styleSetTokens.set(set, token);
  }
  return token;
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
  const capture = context.sourceCapture;
  if (
    capture &&
    capture.offsetsBySource.size > 0 &&
    capture.offsetsBySource.has(markdownSourceCaptureKey(context.sourceScope, id))
  ) {
    return compute();
  }
  const textStart = context.textStartByParagraphId?.get(id);
  const marker = fragment.marker ?? context.listMarkerByParagraphId.get(id);
  const indent = context.listIndentByParagraphId.get(id) ?? (marker?.level ?? 0) * 4;
  const continues = fragment.fragmentIndex > (textStart?.fragmentIndex ?? 0);
  const usesContinuationPrefix =
    !logical && !fragment.marker && (continues || marker !== undefined);
  const allSources = capture?.allSources === true;
  const inAllSourceScopes = capture?.allSourceScopes.has(context.sourceScope) === true;
  const key =
    `${context.tableCell ? 1 : 0}|${context.displayMode ?? ''}|${context.sourceScope}|` +
    `${allSources ? 1 : 0}|${inAllSourceScopes ? 1 : 0}|` +
    `${textStart?.fragmentIndex ?? -1}|${indent}|${usesContinuationPrefix ? 1 : 0}|` +
    `${styleSetToken(context.codeCharacterStyles)}|${styleSetToken(context.horizontalRuleParagraphStyles)}`;
  const cached = paragraphMemos.get(fragment);
  if (cached && cached.key === key && cached.marker === marker) {
    return cached.value;
  }
  const value = compute();
  paragraphMemos.set(fragment, { key, marker, value });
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
  const capture = context.sourceCapture;
  const allSources = capture?.allSources === true;
  const inAllSourceScopes = capture?.allSourceScopes.has(context.sourceScope) === true;
  const key =
    `${context.tableCell ? 1 : 0}|${context.tableSyntax ?? 'gfm'}|${context.displayMode ?? ''}|` +
    `${context.sourceScope}|${allSources ? 1 : 0}|${inAllSourceScopes ? 1 : 0}|` +
    `${styleSetToken(context.codeCharacterStyles)}|${styleSetToken(context.horizontalRuleParagraphStyles)}`;
  const cached = tableMemos.get(fragment);
  if (cached && cached.key === key) return cached.value;
  const value = compute();
  tableMemos.set(fragment, { key, value });
  return value;
}
