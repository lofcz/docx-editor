import {
  atomToken,
  paragraphAtomsWithAnchors,
  markdownAtoms,
  sourceTextOf,
  type MarkdownAtom,
} from './markdown-atoms.ts';
import {
  anchorProjection,
  createMediaRendering,
  destination,
  imageMarkdown,
  remainingAnchors,
} from './markdown-media.ts';
import { closingRule, rulesOfNextParagraph } from './markdown-horizontal-rule.ts';
import { markdownWarnings } from './markdown-warnings.ts';
import type { MarkdownImageAsset, MarkdownLayoutOptions } from './media-types.ts';
// Record-only Markdown translation. No OOXML or package reads belong in this file.

import {
  forEachSemanticStory,
  leadingBreakTextStarts,
  lineSegments,
  type AnchoredDrawingRecord,
  type BlockFragmentRecord,
  type InlineDrawingRecord,
  type PageRecord,
  type ParagraphFragmentRecord,
  type SemanticLayout,
  type StyleSpanRecord,
} from '@docx-editor.dev/core/layout';
import type { ExportSemanticLayout } from '@docx-editor.dev/core/export';
import {
  markdownSourceCaptureKey,
  MarkdownInlineWriter,
  styledDrawingMarkdown,
  type MarkdownTextToken,
} from './markdown-inline.ts';
import {
  concatMarkdown,
  freezeMarkdownSourceMap,
  EMPTY_MAPPED_MARKDOWN,
  indentContinuationLines,
  literalMarkdown,
  quoteMarkdownLines,
  preserveLeadingWhitespace,
  shiftedParagraphs,
  wrapMarkdown,
  withSourceParagraphs,
  type MappedMarkdown,
} from './markdown-source-map.ts';
import {
  assertNever,
  indexTableBlocks,
  logicalBlocks,
  mergeRows,
  nestedTableMarkdown,
  tableNeedsHtml,
  tableMarkdown,
  type LogicalBlock,
  type TableProjection,
  type TranslationContext,
} from './markdown-logical.ts';
import {
  buildMarkdownReviewBindings,
  buildMarkdownSourceCapture,
  indexPageReviewArtifacts,
  type MarkdownPageProjectionValues,
} from './markdown-review-bindings.ts';
import {
  buildNoteLabels,
  buildNoteStoryIndexes,
  EMPTY_NOTE_STORIES,
  type NoteProjection,
} from './markdown-notes.ts';
import {
  memoizedPageBodyMarkdown,
  memoizedSingleParagraphMarkdown,
  memoizedSingleTableMarkdown,
} from './markdown-block-memo.ts';
import type { MarkdownExportResult, MarkdownPage } from './markdown-types.ts';

const EMPTY_REVIEW_ARTIFACTS = Object.freeze([]);

/** Stable identity for one translated story, keyed the way capture consumers expect. */
function markdownSourceScope(
  rootStory: 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'note-separator',
  partName: string,
  noteScopeId: string | null
): string {
  switch (rootStory) {
    case 'body':
      return 'body';
    case 'header':
    case 'footer':
      return `${rootStory}:${partName}`;
    case 'footnote':
    case 'endnote':
      return `${rootStory}:${noteScopeId ?? partName}`;
    case 'note-separator':
      return `note-separator:${partName}`;
  }
}

function drawingContentMarkdown(
  drawing: InlineDrawingRecord | AnchoredDrawingRecord,
  context: TranslationContext
): string {
  return imageMarkdown(drawing, context.media, context.tableCell);
}

function fallbackDrawings(context: TranslationContext): MappedMarkdown {
  return concatMarkdown(
    remainingAnchors(context.anchors, context.media, context.pageIndex).map((drawing) =>
      mappedDrawingMarkdown(drawing, context, drawingContentMarkdown(drawing, context))
    ),
    '\n\n'
  );
}

function capturesParagraph(context: TranslationContext, paragraphId: string): boolean {
  const capture = context.sourceCapture;
  return Boolean(
    capture &&
    (capture.allSources ||
      capture.allSourceScopes.has(context.sourceScope) ||
      capture.offsetsBySource.has(markdownSourceCaptureKey(context.sourceScope, paragraphId)))
  );
}

function mappedDrawingMarkdown(
  drawing: InlineDrawingRecord | AnchoredDrawingRecord,
  context: TranslationContext,
  markdown: string
): MappedMarkdown {
  if (markdown.length === 0) return EMPTY_MAPPED_MARKDOWN;
  if (!capturesParagraph(context, drawing.paragraphId)) return literalMarkdown(markdown);
  return {
    markdown,
    sources: [
      {
        sourceScope: context.sourceScope,
        paragraphId: drawing.paragraphId,
        sourceStart: drawing.start,
        sourceEnd: drawing.start + 1,
        markdownStart: 0,
        markdownEnd: markdown.length,
        exact: false,
      },
    ],
  };
}

function noteNavigationMarkdown(span: StyleSpanRecord, context: TranslationContext): string | null {
  if (!span.noteNav) return null;
  switch (span.noteNav.direction) {
    case 'to-note': {
      const label = context.noteLabelByScope.get(span.noteNav.scopeId);
      if (label) context.emittedNoteLabels?.add(label);
      return label ? `[^${label}]` : '';
    }
    case 'to-body':
      return '';
    default:
      return assertNever(span.noteNav.direction);
  }
}

function trimTokenWhitespace(tokens: readonly MarkdownTextToken[]): {
  readonly leading: readonly MarkdownTextToken[];
  readonly content: readonly MarkdownTextToken[];
  readonly trailing: readonly MarkdownTextToken[];
} {
  const content = tokens.map((token) => ({ ...token }));
  const leading: MarkdownTextToken[] = [];
  for (let index = 0; index < content.length; index += 1) {
    const token = content[index]!;
    if (token.sourceText.length === 0) continue;
    const kept = token.sourceText.trimStart();
    const width = token.sourceText.length - kept.length;
    if (width === 0) break;
    leading.push({ ...token, sourceText: token.sourceText.slice(0, width) });
    content[index] = {
      ...token,
      sourceText: kept,
      sourceOffset: (token.sourceOffset ?? 0) + width,
    };
    if (content[index]!.sourceText.length > 0) break;
  }
  const trailing: MarkdownTextToken[] = [];
  for (let index = content.length - 1; index >= 0; index -= 1) {
    const token = content[index]!;
    if (token.sourceText.length === 0) continue;
    // `trimEnd`, not `/\s+$/`: the same character set in linear time. The pattern retries
    // from every position of a whitespace run that does not reach the end.
    const kept = token.sourceText.trimEnd();
    if (kept.length === token.sourceText.length) break;
    trailing.push({
      ...token,
      sourceText: token.sourceText.slice(kept.length),
      sourceOffset: (token.sourceOffset ?? 0) + kept.length,
    });
    content[index] = { ...token, sourceText: kept };
    if (content[index]!.sourceText.length > 0) break;
  }
  // Collected back to front; one reverse keeps a long whitespace-only tail linear, where
  // `unshift` per token would move the whole array each time.
  trailing.reverse();
  return { leading, content, trailing };
}

function textTokensMarkdown(
  tokens: readonly MarkdownTextToken[],
  context: TranslationContext
): MappedMarkdown {
  const writer = new MarkdownInlineWriter(context);
  for (const token of tokens) writer.writeText(token);
  return writer.finishMapped();
}

function markdownLinkSuffix(href: string, tooltip?: string): string {
  // Entity references preserve authored title characters without creating Markdown syntax.
  const entities: Record<string, string> = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    '\\': '&#92;',
    '\r': '&#13;',
    '\n': '&#10;',
  };
  const title =
    tooltip === undefined ? '' : ` "${tooltip.replace(/[&<>"\\\r\n]/g, (c) => entities[c]!)}"`;
  return `](${destination(href)}${title})`;
}

function linkedSpansMarkdown(
  tokens: readonly MarkdownTextToken[],
  href: string,
  context: TranslationContext,
  tooltip?: string
): MappedMarkdown {
  const suffix = markdownLinkSuffix(href, tooltip);
  const { leading, content, trailing } = trimTokenWhitespace(tokens);
  const before = textTokensMarkdown(leading, context);
  const label = textTokensMarkdown(content, context);
  const after = textTokensMarkdown(trailing, context);
  if (label.markdown.length === 0 && before.markdown.length + after.markdown.length > 0) {
    return wrapMarkdown(concatMarkdown([before, after]), '[', suffix);
  }
  return concatMarkdown([
    before,
    label.markdown.length > 0
      ? concatMarkdown([literalMarkdown('['), label, literalMarkdown(suffix)])
      : EMPTY_MAPPED_MARKDOWN,
    after,
  ]);
}

function sameMarkdownLink(left: StyleSpanRecord['link'], right: StyleSpanRecord['link']): boolean {
  return (
    left === right ||
    (left !== undefined &&
      right !== undefined &&
      left.id === right.id &&
      left.kind === right.kind &&
      left.href === right.href &&
      left.anchor === right.anchor &&
      left.tooltip === right.tooltip)
  );
}

function atomLink(atom: MarkdownAtom): StyleSpanRecord['link'] {
  return atom.kind === 'span' ? atom.span.link : atom.drawing.formatting?.link;
}

function writeSpanAtoms(
  atoms: readonly MarkdownAtom[],
  context: TranslationContext,
  writer: MarkdownInlineWriter,
  insideLink = false
): void {
  for (let index = 0; index < atoms.length; index += 1) {
    const atom = atoms[index]!;
    const link = atomLink(atom);
    if (
      !insideLink &&
      !(atom.kind === 'span' && atom.span.noteNav) &&
      (link?.kind === 'external' || link?.kind === 'internal') &&
      link.href
    ) {
      const linked: MarkdownAtom[] = [atom];
      while (atoms[index + 1]) {
        const next = atoms[index + 1]!;
        if ((next.kind === 'span' && next.span.noteNav) || !sameMarkdownLink(link, atomLink(next)))
          break;
        linked.push(next);
        index += 1;
      }
      if (linked.every((item) => item.kind === 'span')) {
        writer.writeMappedBoundary(
          linkedSpansMarkdown(
            linked.map((item) => atomToken(item as Extract<MarkdownAtom, { kind: 'span' }>)),
            link.href,
            context,
            link.tooltip
          )
        );
      } else {
        const label = new MarkdownInlineWriter(context);
        writeSpanAtoms(linked, context, label, true);
        const value = label.finishMapped();
        if (value.markdown.length)
          writer.writeMappedBoundary(
            wrapMarkdown(value, '[', markdownLinkSuffix(link.href, link.tooltip))
          );
      }
      continue;
    }
    if (atom.kind === 'drawing') {
      const drawing = drawingContentMarkdown(atom.drawing, context);
      const mapped = mappedDrawingMarkdown(atom.drawing, context, drawing);
      writer.writeMappedBoundary(
        atom.drawing.kind === 'inlineDrawing'
          ? styledDrawingMarkdown(atom.drawing, mapped, context)
          : mapped
      );
      if (drawing.length === 0 && omittedDrawingNeedsBoundary(atoms, index)) {
        writer.writeBoundary(' ');
      }
      continue;
    }
    const paragraphId = atom.span.range.paragraphId;
    const navigation = noteNavigationMarkdown(atom.span, context);
    if (navigation !== null) {
      if (navigation.length > 0 && capturesParagraph(context, paragraphId)) {
        writer.writeMappedBoundary({
          markdown: navigation,
          sources: [
            {
              sourceScope: context.sourceScope,
              paragraphId,
              sourceStart: atom.span.range.start,
              sourceEnd: atom.span.range.end,
              markdownStart: 0,
              markdownEnd: navigation.length,
              exact: false,
            },
          ],
        });
      } else writer.writeBoundary(navigation);
      continue;
    }
    writer.writeText(atomToken(atom));
  }
}

function atomText(atom: MarkdownAtom | undefined): string {
  return atom?.kind === 'span' ? atomToken(atom).sourceText : '';
}

function omittedDrawingNeedsBoundary(atoms: readonly MarkdownAtom[], index: number): boolean {
  if (atoms[index - 1]?.kind === 'drawing') return false;
  let nextIndex = index + 1;
  while (atoms[nextIndex]?.kind === 'drawing') nextIndex += 1;
  const before = atomText(atoms[index - 1]);
  const after = atomText(atoms[nextIndex]);
  return /[\p{L}\p{N}_]\p{M}*$/u.test(before) && /^[\p{L}\p{N}_]\p{M}*/u.test(after);
}

function paragraphBody(
  fragments: readonly ParagraphFragmentRecord[],
  context: TranslationContext
): MappedMarkdown {
  const writer = new MarkdownInlineWriter(context);
  const atoms: MarkdownAtom[] = [];
  for (const fragment of fragments) {
    for (const line of fragment.lines) {
      for (const segment of lineSegments(line)) atoms.push(...markdownAtoms(segment));
    }
  }
  writeSpanAtoms(
    paragraphAtomsWithAnchors(atoms, context.anchors, fragments[0]?.paragraphId ?? ''),
    context,
    writer
  );
  return writer.finishMapped();
}

function paragraphIsUniformlyBold(fragments: readonly ParagraphFragmentRecord[]): boolean {
  let hasText = false;
  for (const fragment of fragments) {
    for (const line of fragment.lines) {
      for (const segment of lineSegments(line)) {
        for (const span of segment.spans) {
          if (sourceTextOf(span).trim().length === 0) continue;
          hasText = true;
          if (!span.style.bold) return false;
        }
      }
    }
  }
  return hasText;
}

function paragraphMarkdown(
  laidOut: readonly ParagraphFragmentRecord[],
  context: TranslationContext,
  logical = true
): MappedMarkdown {
  // A paragraph that opens with a page or column break lays it out at the end of the page before.
  // The break writes nothing, so the text after it starts the paragraph and carries its heading.
  const textStart = context.textStartByParagraphId?.get(laidOut[0]?.paragraphId ?? '');
  const fragments =
    textStart === undefined
      ? laidOut
      : laidOut.filter((fragment) => fragment.fragmentIndex >= textStart.fragmentIndex);
  const first = fragments[0];
  if (!first) return EMPTY_MAPPED_MARKDOWN;
  const continues = first.fragmentIndex > (textStart?.fragmentIndex ?? 0);
  const headingLevel = first.outlineLevel === null ? null : first.outlineLevel + 1;
  const heading =
    !context.tableCell && headingLevel !== null && headingLevel >= 1 && headingLevel <= 9
      ? `${'#'.repeat(Math.min(headingLevel, 6))} `
      : '';
  // Literal non-breaking spaces preserve authored leading whitespace without HTML entities or a
  // four-space Markdown code block. List indentation is added structurally below. A heading
  // already carries uniform bold semantics of its own.
  const body = preserveLeadingWhitespace(
    paragraphBody(
      fragments,
      heading.length > 0
        ? {
            ...context,
            hardBreakHtml: true,
            suppressBold: paragraphIsUniformlyBold(fragments),
          }
        : context
    )
  );
  const marker = first.marker ?? context.listMarkerByParagraphId.get(first.paragraphId);
  const indent = ' '.repeat(
    context.listIndentByParagraphId.get(first.paragraphId) ?? (marker?.level ?? 0) * 4
  );
  let projected: MappedMarkdown;
  // A page's fragment without its own marker continues the item. That includes the line of a
  // page break that opens the item, whose marker layout publishes with the text after it.
  if (!logical && !first.marker && (continues || marker)) {
    if (!marker) projected = body;
    else {
      const bullet = marker.numFmt === 'bullet' ? '-' : `${marker.ordinal ?? 1}.`;
      projected = wrapMarkdown(body, `${indent}${' '.repeat(bullet.length + 1)}`);
    }
  } else if (marker) {
    const bullet = marker.numFmt === 'bullet' ? '-' : `${marker.ordinal ?? 1}.`;
    // CommonMark permits a heading as list-item content. Preserve both authored semantics so a
    // numbered DOCX heading remains navigable without losing its visible ordinal.
    projected = wrapMarkdown(body, `${indent}${bullet} ${heading}`);
  } else projected = wrapMarkdown(body, heading);
  // A border alone is ambiguous. Only the caller's explicit style identity opts into rules.
  // Retain a zero-width native paragraph extent; the thematic-break syntax is generated.
  const edge = closingRule(fragments, context.nextParagraphRules);
  if (
    !context.tableCell &&
    !marker &&
    !heading &&
    body.markdown === '' &&
    first.styleId &&
    context.horizontalRuleParagraphStyles?.has(first.styleId) &&
    fragments.every(
      (fragment) =>
        fragment.range.start === 0 &&
        fragment.range.end === 0 &&
        fragment.lines.every((line) => !line.spans.length && !line.drawings?.length)
    ) &&
    edge?.val === 'single' &&
    edge.widthPt > 0 &&
    fragments.every((fragment) =>
      (fragment.borders ?? []).every(
        (border) => border.side === 'bottom' || border.side === 'between'
      )
    )
  ) {
    projected = literalMarkdown('---');
  }
  const styleId = first.styleId?.trim().toLowerCase();
  if (!context.tableCell && (styleId === 'quote' || styleId === 'intensequote')) {
    projected = quoteMarkdownLines(projected);
  }
  if (
    !context.sourceCapture?.allSources &&
    !context.sourceCapture?.allSourceScopes.has(context.sourceScope)
  )
    return projected;
  // When tracked paragraph-mark deletions join paragraphs (ECMA-376 Part 1 §17.13.5.15,
  // w:del / CT_TrackChange), a layout fragment's range or lines can belong to an earlier
  // joined paragraphId than `first.paragraphId`. Group extents by their actual owner so
  // sourceStart/sourceEnd stay within each paragraph's own model offsets.
  const byParagraph = new Map<string, { start: number; end: number }>();
  const addRange = (paragraphId: string, start: number, end: number): void => {
    const existing = byParagraph.get(paragraphId);
    if (existing) {
      existing.start = Math.min(existing.start, start);
      existing.end = Math.max(existing.end, end);
    } else {
      byParagraph.set(paragraphId, { start, end });
    }
  };
  for (const fragment of laidOut) {
    if (fragment.range) {
      addRange(
        fragment.range.paragraphId ?? fragment.paragraphId,
        fragment.range.start,
        fragment.range.end
      );
    } else {
      for (const line of fragment.lines) {
        addRange(line.range.paragraphId ?? fragment.paragraphId, line.range.start, line.range.end);
      }
    }
  }
  if (byParagraph.size === 0) addRange(first.paragraphId, 0, 0);
  const paragraphEntries = [...byParagraph.entries()].map(([paragraphId, bounds]) => ({
    sourceScope: context.sourceScope,
    paragraphId,
    sourceStart: bounds.start,
    sourceEnd: bounds.end,
    ...(context.sourceCapture?.allSources
      ? { markdownStart: 0, markdownEnd: projected.markdown.length }
      : {}),
  }));
  return withSourceParagraphs(projected, paragraphEntries);
}

function renderLogicalBlocks(
  blocks: readonly LogicalBlock[],
  context: TranslationContext,
  nested = false,
  pageScoped = false
): MappedMarkdown {
  const rendered = blocks.map((block) => {
    switch (block.kind) {
      case 'paragraph':
        return block.fragments.length === 1
          ? memoizedSingleParagraphMarkdown(block.fragments[0]!, context, !pageScoped, () =>
              paragraphMarkdown(block.fragments, context, !pageScoped)
            )
          : paragraphMarkdown(block.fragments, context, !pageScoped);
      case 'table': {
        const computeTable = () =>
          context.tableCell ||
          context.tableSyntax === 'html' ||
          (context.tableSyntax === 'auto' && tableNeedsHtml(block.fragments, context))
            ? nestedTableMarkdown(block.fragments, context, pageScoped, renderLogicalBlocks)
            : tableMarkdown(block.fragments, context, pageScoped, renderLogicalBlocks);
        return block.fragments.length === 1
          ? memoizedSingleTableMarkdown(block.fragments[0]!, context, computeTable)
          : computeTable();
      }
      default:
        return assertNever(block);
    }
  });
  const keptLength =
    rendered.length > 0 && rendered[rendered.length - 1]!.markdown.length === 0
      ? rendered.length - 1
      : rendered.length;
  // Consecutive paragraphs of one quote style form one multi-paragraph blockquote.
  const quoteOf = (index: number): string | null => {
    const block = blocks[index];
    if (context.tableCell || block?.kind !== 'paragraph') return null;
    const style = block.fragments[0]?.styleId?.trim().toLowerCase();
    return style === 'quote' || style === 'intensequote' ? style : null;
  };
  const joined: MappedMarkdown[] = [];
  let index = 0;
  while (index < keptLength) {
    const quote = quoteOf(index);
    if (quote !== null && index + 1 < keptLength && quoteOf(index + 1) === quote) {
      const group: MappedMarkdown[] = [rendered[index]!];
      index += 1;
      while (index < keptLength && quoteOf(index) === quote) {
        group.push(rendered[index]!);
        index += 1;
      }
      joined.push(concatMarkdown(group, '\n>\n'));
    } else {
      joined.push(rendered[index]!);
      index += 1;
    }
  }
  const visible = concatMarkdown(
    joined,
    nested && (context.tableSyntax === undefined || context.tableSyntax === 'gfm') ? '\n' : '\n\n'
  );
  if (keptLength === rendered.length) return visible;
  const trailing = rendered[keptLength]!.paragraphs;
  if (!trailing || trailing.length === 0) return visible;
  return withSourceParagraphs(visible, [
    ...(visible.paragraphs ?? []),
    ...shiftedParagraphs(trailing, visible.markdown.length),
  ]);
}

function bodyBlocks(layout: SemanticLayout): LogicalBlock[] {
  return logicalBlocks(layout.pages.flatMap((page) => page.fragments));
}

function markerWidth(marker: NonNullable<ParagraphFragmentRecord['marker']>): number {
  return (marker.numFmt === 'bullet' ? '-' : `${marker.ordinal ?? 1}.`).length + 1;
}

function indexLists(
  blocks: readonly LogicalBlock[],
  indentation: Map<string, number>,
  markers: Map<string, NonNullable<ParagraphFragmentRecord['marker']>>
): void {
  const ancestorWidths = new Map<number, number>();
  let previous: ParagraphFragmentRecord['marker'];
  for (const block of blocks) {
    if (block.kind === 'table') {
      ancestorWidths.clear();
      previous = undefined;
      for (const row of mergeRows(block.fragments, false)) {
        for (const cell of row.cells) {
          indexLists(logicalBlocks(cell.blocks), indentation, markers);
        }
      }
      continue;
    }
    const first = block.fragments[0];
    if (!first) continue;
    const marker = block.fragments.find((fragment) => fragment.marker)?.marker;
    if (!marker) {
      ancestorWidths.clear();
      previous = undefined;
      continue;
    }
    // A level restart can allocate a new instance of the parent's numbering definition.
    // Older layout records identify only the instance, so keep their original boundary.
    if (
      previous?.numId !== marker.numId &&
      (marker.abstractNumId === undefined || previous?.abstractNumId !== marker.abstractNumId)
    )
      ancestorWidths.clear();
    previous = marker;
    let columns = 0;
    for (let level = 0; level < marker.level; level += 1) {
      columns += ancestorWidths.get(level) ?? 0;
    }
    indentation.set(first.paragraphId, columns);
    markers.set(first.paragraphId, marker);
    ancestorWidths.set(marker.level, markerWidth(marker));
    for (const level of ancestorWidths.keys()) {
      if (level > marker.level) ancestorWidths.delete(level);
    }
  }
}

function buildTranslationIndexes(
  layout: SemanticLayout
): Pick<
  TranslationContext,
  'listIndentByParagraphId' | 'listMarkerByParagraphId' | 'tablesById' | 'textStartByParagraphId'
> {
  const listIndentByParagraphId = new Map<string, number>();
  const listMarkerByParagraphId = new Map<string, NonNullable<ParagraphFragmentRecord['marker']>>();
  const tablesById = new Map<string, TableProjection>();
  indexLists(bodyBlocks(layout), listIndentByParagraphId, listMarkerByParagraphId);
  forEachSemanticStory(layout, ({ story, host }) => {
    // Headers and footers are page occurrences, not one logical document stream. Their table ids
    // intentionally repeat across pages, so `storyMarkdown` indexes each occurrence. Note tables
    // do span pages and retain one document-wide projection; note list scopes are indexed later
    // from the exact logical or page-local blocks each definition emits.
    if (story === 'header' || story === 'footer' || story === 'note-separator') return;
    indexTableBlocks(host.fragments, tablesById);
  });
  return {
    listIndentByParagraphId,
    listMarkerByParagraphId,
    tablesById,
    textStartByParagraphId: leadingBreakTextStarts(layout.pages),
  };
}

function pageBody(
  page: PageRecord,
  context: TranslationContext
): { readonly value: MappedMarkdown; readonly noteLabels: ReadonlySet<string> } {
  return memoizedPageBodyMarkdown(page, context, () => {
    const blocks = logicalBlocks(page.fragments);
    const listIndentByParagraphId = new Map<string, number>();
    const listMarkerByParagraphId = new Map<
      string,
      NonNullable<ParagraphFragmentRecord['marker']>
    >();
    const noteLabels = new Set<string>();
    indexLists(blocks, listIndentByParagraphId, listMarkerByParagraphId);
    const pageContext = {
      ...context,
      pageIndex: page.index,
      anchors: anchorProjection(page.anchoredDrawings ?? [], context.media),
      listIndentByParagraphId,
      listMarkerByParagraphId,
      emittedNoteLabels: noteLabels,
    };
    const markdown = renderLogicalBlocks(blocks, pageContext, false, true);
    const anchored = fallbackDrawings(pageContext);
    return {
      value:
        anchored.markdown.length === 0
          ? markdown
          : markdown.markdown.length === 0
            ? anchored
            : concatMarkdown([markdown, anchored], '\n\n'),
      noteLabels,
    };
  });
}

function storyMarkdown(
  story: {
    readonly kind: 'header' | 'footer';
    readonly partName: string;
    readonly fragments: readonly BlockFragmentRecord[];
    readonly anchoredDrawings?: readonly AnchoredDrawingRecord[];
  },
  context: TranslationContext
): MappedMarkdown {
  const listIndentByParagraphId = new Map<string, number>();
  const listMarkerByParagraphId = new Map<string, NonNullable<ParagraphFragmentRecord['marker']>>();
  const tablesById = new Map<string, TableProjection>();
  indexLists(logicalBlocks(story.fragments), listIndentByParagraphId, listMarkerByParagraphId);
  indexTableBlocks(story.fragments, tablesById);
  const storyContext: TranslationContext = {
    ...context,
    sourceScope: markdownSourceScope(story.kind, story.partName, null),
    anchors: anchorProjection(story.anchoredDrawings ?? [], context.media),
    listIndentByParagraphId,
    listMarkerByParagraphId,
    tablesById,
  };
  const body = renderLogicalBlocks(logicalBlocks(story.fragments), storyContext);
  return concatMarkdown(
    [body, fallbackDrawings(storyContext)].filter((value) => value.markdown.length > 0),
    '\n\n'
  );
}

function visibleNoteContinuation(
  note: NoteProjection,
  label: string,
  body: MappedMarkdown
): MappedMarkdown {
  const title = note.kind === 'footnote' ? 'Footnote' : 'Endnote';
  const heading = `> **${title} ${label} (continued):**`;
  if (body.markdown.length === 0) return literalMarkdown(heading);
  return concatMarkdown([literalMarkdown(`${heading}\n>\n`), quoteMarkdownLines(body)]);
}

function noteDefinitions(
  stories: ReadonlyMap<string, NoteProjection>,
  context: TranslationContext,
  pageScoped = false,
  localReferenceLabels: ReadonlySet<string> = new Set(),
  previouslyRenderedScopes: Set<string> = new Set()
): MappedMarkdown {
  const definitions: MappedMarkdown[] = [];
  for (const [scopeId, note] of stories) {
    const label = context.noteLabelByScope.get(scopeId);
    if (!label) continue;
    const logical = logicalBlocks(note.blocks);
    const listIndentByParagraphId = new Map<string, number>();
    const listMarkerByParagraphId = new Map<
      string,
      NonNullable<ParagraphFragmentRecord['marker']>
    >();
    // A full note definition joins every physical occurrence of one scope, so its list ancestry
    // must cross page boundaries. A page definition receives only that page's blocks and therefore
    // rebases an orphan child or continuation when its ancestor is not part of the projection.
    indexLists(logical, listIndentByParagraphId, listMarkerByParagraphId);
    const noteContext = {
      ...context,
      sourceScope: markdownSourceScope(note.kind, '', scopeId),
      // Core note stories expose inline drawings only. Do not inherit body anchors.
      anchors: undefined,
      listIndentByParagraphId,
      listMarkerByParagraphId,
    };
    const body = renderLogicalBlocks(logical, noteContext, false, pageScoped);
    const isContinuation =
      pageScoped && previouslyRenderedScopes.has(scopeId) && !localReferenceLabels.has(label);
    if (pageScoped) previouslyRenderedScopes.add(scopeId);
    if (isContinuation) {
      definitions.push(visibleNoteContinuation(note, label, body));
      continue;
    }
    const indented = indentContinuationLines(body, '    ');
    definitions.push(wrapMarkdown(indented, `[^${label}]: `));
  }
  return concatMarkdown(definitions, '\n\n');
}

function withDefinitions(markdown: MappedMarkdown, definitions: MappedMarkdown): MappedMarkdown {
  if (definitions.markdown.length === 0 && !definitions.paragraphs?.length) return markdown;
  return joinVisibleMarkdown([markdown, definitions]);
}

function joinVisibleMarkdown(values: readonly MappedMarkdown[]): MappedMarkdown {
  let single: MappedMarkdown | null = null;
  let activeCount = 0;
  for (let i = 0; i < values.length; i += 1) {
    const value = values[i]!;
    if (
      value.markdown.length > 0 ||
      (value.paragraphs !== undefined && value.paragraphs.length > 0)
    ) {
      single = value;
      activeCount += 1;
    }
  }
  if (activeCount === 0) return EMPTY_MAPPED_MARKDOWN;
  if (activeCount === 1 && single !== null && single.markdown.length > 0) return single;
  const paragraphs: NonNullable<MappedMarkdown['paragraphs']>[number][] = [];
  let cursor = 0;
  let hasVisible = false;
  for (const value of values) {
    if (value.markdown.length > 0 && hasVisible) cursor += 2;
    if (value.paragraphs && value.paragraphs.length > 0) {
      paragraphs.push(...shiftedParagraphs(value.paragraphs, cursor));
    }
    cursor += value.markdown.length;
    if (value.markdown.length > 0) hasVisible = true;
  }
  return withSourceParagraphs(
    concatMarkdown(
      values.filter((value) => value.markdown.length > 0),
      '\n\n'
    ),
    paragraphs
  );
}

function codeStyleSet(
  value: unknown,
  option = 'codeCharacterStyles'
): ReadonlySet<string> | undefined {
  if (value === undefined) return undefined;
  if (!Array.isArray(value) || value.some((entry) => typeof entry !== 'string' || entry === ''))
    throw new TypeError(`${option} must be an array of style IDs`);
  return value.length > 0 ? new Set(value as readonly string[]) : undefined;
}

/** Translate an immutable exporter-neutral layout snapshot without retaining its producer. @public */
export function exportMarkdownLayout(
  layout: ExportSemanticLayout,
  assets?: readonly MarkdownImageAsset[],
  imageSyntax: 'markdown' | 'html' = 'markdown',
  options: MarkdownLayoutOptions = {}
): MarkdownExportResult {
  if (
    options.tableSyntax !== undefined &&
    options.tableSyntax !== 'gfm' &&
    options.tableSyntax !== 'html' &&
    options.tableSyntax !== 'auto'
  )
    throw new TypeError('tableSyntax must be gfm, html, or auto');
  const codeCharacterStyles = codeStyleSet(options.codeCharacterStyles);
  const horizontalRuleParagraphStyles = codeStyleSet(
    options.horizontalRuleParagraphStyles,
    'horizontalRuleParagraphStyles'
  );
  // Core export sessions always publish the array. The fallback keeps detached layouts produced
  // by older/custom hosts translatable while preserving the same empty immutable contract.
  const reviewArtifacts = layout.reviewArtifacts ?? EMPTY_REVIEW_ARTIFACTS;
  const displayMode = layout.displayMode ?? 'all-markup';
  const indexes = buildTranslationIndexes(layout);
  const notes = buildNoteStoryIndexes(layout);
  const media = assets === undefined ? undefined : createMediaRendering(assets, imageSyntax);
  const inlineControlRanges = new Map<string, { start: number; end: number }[]>();
  if (codeCharacterStyles)
    for (const control of layout.contentControls ?? []) {
      if (control.level !== 'inline' || !control.range) continue;
      const ranges = inlineControlRanges.get(control.range.paragraphId) ?? [];
      ranges.push({ start: control.range.start, end: control.range.end });
      inlineControlRanges.set(control.range.paragraphId, ranges);
    }
  const context: TranslationContext = {
    media,
    anchors: anchorProjection(
      layout.pages.flatMap((page) => page.anchoredDrawings ?? []),
      media
    ),
    noteLabelByScope: buildNoteLabels(layout),
    tableCell: false,
    tableSyntax: options.tableSyntax ?? 'gfm',
    ...(codeCharacterStyles ? { codeCharacterStyles } : {}),
    ...(inlineControlRanges.size ? { inlineControlRanges } : {}),
    ...(horizontalRuleParagraphStyles
      ? { horizontalRuleParagraphStyles, nextParagraphRules: rulesOfNextParagraph(layout) }
      : {}),
    displayMode,
    sourceScope: markdownSourceScope('body', '', null),
    sourceCapture: options.sourceMap
      ? {
          allSources: true,
          allSourceScopes: new Set(),
          offsetsBySource: new Map(),
          ...buildMarkdownSourceCapture(reviewArtifacts),
        }
      : buildMarkdownSourceCapture(reviewArtifacts),
    ...indexes,
  };
  const markdown = withDefinitions(
    joinVisibleMarkdown([
      renderLogicalBlocks(bodyBlocks(layout), context),
      fallbackDrawings(context),
    ]),
    noteDefinitions(notes.document, context)
  );
  const artifactsByPage = indexPageReviewArtifacts(reviewArtifacts);
  const renderedNoteScopes = new Set<string>();
  // A baseline furniture story shares ONE fragments array across its section's pages when it
  // carries no page fields and no anchored drawings; translate each such story once. A story
  // with per-page projections gets a fresh record and fragments per page and misses the memo.
  // Nothing on the furniture path reads `pageIndex`, so the shared translation is exact.
  const furnitureMemo = new WeakMap<
    object,
    { readonly scope: string; readonly value: MappedMarkdown }
  >();
  const furnitureMarkdown = (
    story: NonNullable<PageRecord['header']> | undefined
  ): MappedMarkdown => {
    if (!story) return EMPTY_MAPPED_MARKDOWN;
    const scope = `${story.kind}:${story.partName}`;
    const cached = furnitureMemo.get(story.fragments);
    if (cached && cached.scope === scope) return cached.value;
    const value = storyMarkdown(story, context);
    furnitureMemo.set(story.fragments, { scope, value });
    return value;
  };
  const pageProjectionValues = new Map<number, MarkdownPageProjectionValues>();
  const pages = layout.pages.map((page): MarkdownPage => {
    const pageContext = { ...context, pageIndex: page.index };
    const body = pageBody(page, context);
    const definitions = noteDefinitions(
      notes.byPage.get(page) ?? EMPTY_NOTE_STORIES,
      pageContext,
      true,
      body.noteLabels,
      renderedNoteScopes
    );
    const pageArtifacts = artifactsByPage.get(page.index);
    const values: MarkdownPageProjectionValues = {
      markdown: withDefinitions(body.value, definitions),
      headerMarkdown: furnitureMarkdown(page.header),
      footerMarkdown: furnitureMarkdown(page.footer),
    };
    pageProjectionValues.set(page.index, values);
    return Object.freeze({
      id: page.id,
      number: page.index + 1,
      markdown: values.markdown.markdown,
      headerMarkdown: values.headerMarkdown.markdown,
      footerMarkdown: values.footerMarkdown.markdown,
      comments: Object.freeze(pageArtifacts?.comments ?? []),
      trackedChanges: Object.freeze(pageArtifacts?.trackedChanges ?? []),
    });
  });
  const warnings = markdownWarnings(layout, media);
  return Object.freeze({
    ...(options.sourceMap ? { sourceMap: freezeMarkdownSourceMap(markdown) } : {}),
    media: assets ?? Object.freeze([]),
    warnings: Object.freeze(warnings),
    pages: Object.freeze(pages),
    reviewArtifacts,
    reviewBindings: buildMarkdownReviewBindings(reviewArtifacts, markdown, pageProjectionValues),
    fontResolution: null,
    pagination: Object.freeze({
      source: 'layout-engine',
      scope: 'export-snapshot',
      layoutRevision: layout.revision,
      displayMode,
    }),
    markdown: markdown.markdown,
  });
}
