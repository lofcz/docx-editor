import type {
  MarkdownSourceBoundary,
  MarkdownSourceMap,
  MarkdownSourceParagraph,
  MarkdownSourceTable,
  MarkdownSourceSlice as PublicMarkdownSourceSlice,
} from './markdown-source-types.ts';
export type { MarkdownSourceParagraph } from './markdown-source-types.ts';

/** Internal slices can track either all boundaries or only requested review boundaries. */
export interface MarkdownSourceSlice extends PublicMarkdownSourceSlice {
  readonly completeBoundaries?: boolean;
}

/** Markdown plus the source-backed substrings needed to bind review artifacts. */
export interface MappedMarkdown {
  readonly markdown: string;
  readonly sources: readonly MarkdownSourceSlice[];
  readonly paragraphs?: readonly MarkdownSourceParagraph[];
  readonly tables?: readonly MarkdownSourceTable[];
}

export const EMPTY_MAPPED_MARKDOWN: MappedMarkdown = Object.freeze({
  markdown: '',
  sources: Object.freeze([]),
});

export function freezeMarkdownSourceMap(value: MappedMarkdown): MarkdownSourceMap {
  const compact: PublicMarkdownSourceSlice[] = [];
  let curScope = '';
  let curParaId = '';
  let curSourceStart = 0;
  let curSourceEnd = 0;
  let curMdStart = 0;
  let curMdEnd = 0;
  let curExact = false;
  let hasCurrent = false;
  let boundaries: MarkdownSourceBoundary[] = [];
  const finish = (): void => {
    if (!hasCurrent) return;
    if (curExact) {
      for (let i = 0; i < boundaries.length; i += 1) Object.freeze(boundaries[i]!);
      compact.push(
        Object.freeze({
          sourceScope: curScope,
          paragraphId: curParaId,
          sourceStart: curSourceStart,
          sourceEnd: curSourceEnd,
          markdownStart: curMdStart,
          markdownEnd: curMdEnd,
          exact: true,
          markdownBoundaries: Object.freeze(boundaries),
        })
      );
    } else {
      compact.push(
        Object.freeze({
          sourceScope: curScope,
          paragraphId: curParaId,
          sourceStart: curSourceStart,
          sourceEnd: curSourceEnd,
          markdownStart: curMdStart,
          markdownEnd: curMdEnd,
          exact: false,
        })
      );
    }
  };
  const rawSources = value.sources;
  for (let i = 0; i < rawSources.length; i += 1) {
    const source = rawSources[i]!;
    if (
      hasCurrent &&
      curExact &&
      source.exact &&
      curScope === source.sourceScope &&
      curParaId === source.paragraphId &&
      curSourceEnd === source.sourceStart &&
      curMdEnd === source.markdownStart
    ) {
      curSourceEnd = source.sourceEnd;
      curMdEnd = source.markdownEnd;
    } else {
      finish();
      curScope = source.sourceScope;
      curParaId = source.paragraphId;
      curSourceStart = source.sourceStart;
      curSourceEnd = source.sourceEnd;
      curMdStart = source.markdownStart;
      curMdEnd = source.markdownEnd;
      curExact = source.exact;
      hasCurrent = true;
      boundaries = [];
    }
    const rawBoundaries = source.markdownBoundaries;
    if (rawBoundaries) {
      for (let j = 0; j < rawBoundaries.length; j += 1) {
        const boundary = rawBoundaries[j]!;
        const len = boundaries.length;
        const previous = len > 0 ? boundaries[len - 1] : undefined;
        if (
          previous !== undefined &&
          previous.sourceOffset === boundary.sourceOffset &&
          previous.markdownOffset === boundary.markdownOffset
        ) {
          continue;
        }
        if (len > 1 && previous !== undefined) {
          const before = boundaries[len - 2]!;
          if (
            previous.sourceOffset - before.sourceOffset ===
              previous.markdownOffset - before.markdownOffset &&
            boundary.sourceOffset - previous.sourceOffset ===
              boundary.markdownOffset - previous.markdownOffset
          ) {
            boundaries[len - 1] = {
              sourceOffset: boundary.sourceOffset,
              markdownOffset: boundary.markdownOffset,
            };
            continue;
          }
        }
        boundaries.push({
          sourceOffset: boundary.sourceOffset,
          markdownOffset: boundary.markdownOffset,
        });
      }
    }
  }
  finish();
  const rawParagraphs = value.paragraphs;
  const frozenParagraphs: MarkdownSourceParagraph[] = rawParagraphs
    ? new Array(rawParagraphs.length)
    : [];
  if (rawParagraphs) {
    for (let i = 0; i < rawParagraphs.length; i += 1) {
      frozenParagraphs[i] = Object.freeze({ ...rawParagraphs[i]! });
    }
  }
  const rawTables = value.tables;
  const frozenTables: MarkdownSourceTable[] = rawTables ? new Array(rawTables.length) : [];
  if (rawTables) {
    for (let i = 0; i < rawTables.length; i += 1) {
      frozenTables[i] = Object.freeze({ ...rawTables[i]! });
    }
  }
  return Object.freeze({
    unit: 'utf16-code-unit',
    sources: Object.freeze(compact),
    paragraphs: Object.freeze(frozenParagraphs),
    tables: Object.freeze(frozenTables),
  });
}

function transformedBoundaries(
  source: MarkdownSourceSlice,
  boundaryMap: readonly number[],
  changed: readonly number[]
): readonly MarkdownSourceBoundary[] | undefined {
  const boundaries = source.markdownBoundaries;
  if (!boundaries) return undefined;
  if (!source.completeBoundaries)
    return boundaries.map((boundary) => ({
      ...boundary,
      markdownOffset: boundaryMap[boundary.markdownOffset]!,
    }));
  // A transform can insert syntax inside a formerly linear text interval. Retain boundaries
  // around each insertion so downstream callers never interpolate through generated syntax.
  const expanded: MarkdownSourceBoundary[] = [];
  let changedIndex = 0;
  let high = changed.length;
  while (changedIndex < high) {
    const middle = (changedIndex + high) >>> 1;
    if (changed[middle]! < source.markdownStart) changedIndex = middle + 1;
    else high = middle;
  }
  for (const [index, boundary] of boundaries.entries()) {
    const previous = boundaries[index - 1];
    if (
      previous &&
      boundary.markdownOffset - previous.markdownOffset ===
        boundary.sourceOffset - previous.sourceOffset
    ) {
      while (changedIndex < changed.length && changed[changedIndex]! < boundary.markdownOffset) {
        const offset = changed[changedIndex++]!;
        if (offset > previous.markdownOffset)
          expanded.push({
            sourceOffset: previous.sourceOffset + offset - previous.markdownOffset,
            markdownOffset: boundaryMap[offset]!,
          });
      }
    }
    expanded.push({ ...boundary, markdownOffset: boundaryMap[boundary.markdownOffset]! });
    while (changedIndex < changed.length && changed[changedIndex]! <= boundary.markdownOffset)
      changedIndex += 1;
  }
  return expanded;
}

export function literalMarkdown(markdown: string): MappedMarkdown {
  return markdown.length === 0 ? EMPTY_MAPPED_MARKDOWN : { markdown, sources: [] };
}

function shiftedSources(
  sources: readonly MarkdownSourceSlice[],
  offset: number
): MarkdownSourceSlice[] {
  if (offset === 0) return [...sources];
  return sources.map((source) => ({
    ...source,
    markdownStart: source.markdownStart + offset,
    markdownEnd: source.markdownEnd + offset,
    markdownBoundaries: source.markdownBoundaries?.map((boundary) => ({
      ...boundary,
      markdownOffset: boundary.markdownOffset + offset,
    })),
  }));
}

export function shiftedParagraphs(
  paragraphs: readonly MarkdownSourceParagraph[],
  offset: number
): MarkdownSourceParagraph[] {
  return paragraphs.map((paragraph) => ({
    ...paragraph,
    ...(paragraph.markdownStart === undefined
      ? {}
      : { markdownStart: paragraph.markdownStart + offset }),
    ...(paragraph.markdownEnd === undefined ? {} : { markdownEnd: paragraph.markdownEnd + offset }),
  }));
}

function shiftedTables(
  tables: readonly MarkdownSourceTable[],
  offset: number
): MarkdownSourceTable[] {
  return tables.map((table) => ({
    ...table,
    markdownStart: table.markdownStart + offset,
    markdownEnd: table.markdownEnd + offset,
  }));
}

function pushShiftedBoundary(
  target: MarkdownSourceBoundary[],
  sourceOffset: number,
  markdownOffset: number,
  collapseCollinear: boolean
): void {
  const len = target.length;
  const previous = len > 0 ? target[len - 1] : undefined;
  if (
    previous !== undefined &&
    previous.sourceOffset === sourceOffset &&
    previous.markdownOffset === markdownOffset
  ) {
    return;
  }
  if (collapseCollinear && len > 1) {
    const before = target[len - 2]!;
    if (
      previous !== undefined &&
      previous.sourceOffset - before.sourceOffset ===
        previous.markdownOffset - before.markdownOffset &&
      sourceOffset - previous.sourceOffset === markdownOffset - previous.markdownOffset
    ) {
      target[len - 1] = { sourceOffset, markdownOffset };
      return;
    }
  }
  target.push({ sourceOffset, markdownOffset });
}

export function concatMarkdown(values: readonly MappedMarkdown[], separator = ''): MappedMarkdown {
  const count = values.length;
  if (count === 0) return EMPTY_MAPPED_MARKDOWN;
  if (count === 1) return values[0]!;
  const chunks: string[] = [];
  let offset = 0;
  const sources: MarkdownSourceSlice[] = [];
  const paragraphs: MarkdownSourceParagraph[] = [];
  const tables: MarkdownSourceTable[] = [];
  const sepLen = separator.length;
  let activeExact: {
    sourceScope: string;
    paragraphId: string;
    sourceStart: number;
    sourceEnd: number;
    markdownStart: number;
    markdownEnd: number;
    completeBoundaries: boolean | undefined;
    boundaries: MarkdownSourceBoundary[];
  } | null = null;
  const flushActive = (): void => {
    if (!activeExact) return;
    sources.push({
      sourceScope: activeExact.sourceScope,
      paragraphId: activeExact.paragraphId,
      sourceStart: activeExact.sourceStart,
      sourceEnd: activeExact.sourceEnd,
      markdownStart: activeExact.markdownStart,
      markdownEnd: activeExact.markdownEnd,
      exact: true,
      markdownBoundaries: activeExact.boundaries,
      ...(activeExact.completeBoundaries ? { completeBoundaries: true } : {}),
    });
    activeExact = null;
  };
  for (let index = 0; index < count; index += 1) {
    const value = values[index]!;
    if (index > 0 && sepLen > 0) {
      chunks.push(separator);
      offset += sepLen;
    }
    const valueSources = value.sources;
    if (valueSources.length > 0) {
      for (let i = 0; i < valueSources.length; i += 1) {
        const source = valueSources[i]!;
        const shiftedStart = source.markdownStart + offset;
        const shiftedEnd = source.markdownEnd + offset;
        if (
          activeExact !== null &&
          source.exact &&
          activeExact.sourceScope === source.sourceScope &&
          activeExact.paragraphId === source.paragraphId &&
          activeExact.completeBoundaries === source.completeBoundaries &&
          activeExact.sourceEnd === source.sourceStart &&
          activeExact.markdownEnd === shiftedStart
        ) {
          activeExact.sourceEnd = source.sourceEnd;
          activeExact.markdownEnd = shiftedEnd;
          const rawBoundaries = source.markdownBoundaries;
          if (rawBoundaries) {
            const collapse = activeExact.completeBoundaries === true;
            for (let j = 0; j < rawBoundaries.length; j += 1) {
              const b = rawBoundaries[j]!;
              pushShiftedBoundary(
                activeExact.boundaries,
                b.sourceOffset,
                b.markdownOffset + offset,
                collapse
              );
            }
          }
          continue;
        }
        flushActive();
        if (source.exact && source.markdownBoundaries !== undefined) {
          const rawBoundaries = source.markdownBoundaries;
          const collapse = source.completeBoundaries === true;
          const boundaries: MarkdownSourceBoundary[] = [];
          for (let j = 0; j < rawBoundaries.length; j += 1) {
            const b = rawBoundaries[j]!;
            pushShiftedBoundary(boundaries, b.sourceOffset, b.markdownOffset + offset, collapse);
          }
          activeExact = {
            sourceScope: source.sourceScope,
            paragraphId: source.paragraphId,
            sourceStart: source.sourceStart,
            sourceEnd: source.sourceEnd,
            markdownStart: shiftedStart,
            markdownEnd: shiftedEnd,
            completeBoundaries: source.completeBoundaries,
            boundaries,
          };
        } else if (offset === 0) {
          sources.push(source);
        } else {
          sources.push({
            ...source,
            markdownStart: shiftedStart,
            markdownEnd: shiftedEnd,
            markdownBoundaries: undefined,
          });
        }
      }
    }
    const valueParagraphs = value.paragraphs;
    if (valueParagraphs && valueParagraphs.length > 0) {
      if (offset === 0) {
        for (let i = 0; i < valueParagraphs.length; i += 1) paragraphs.push(valueParagraphs[i]!);
      } else {
        for (let i = 0; i < valueParagraphs.length; i += 1) {
          const paragraph = valueParagraphs[i]!;
          const start = paragraph.markdownStart;
          const end = paragraph.markdownEnd;
          if (start !== undefined && end !== undefined) {
            paragraphs.push({
              ...paragraph,
              markdownStart: start + offset,
              markdownEnd: end + offset,
            });
          } else if (start !== undefined) {
            paragraphs.push({ ...paragraph, markdownStart: start + offset });
          } else if (end !== undefined) {
            paragraphs.push({ ...paragraph, markdownEnd: end + offset });
          } else {
            paragraphs.push(paragraph);
          }
        }
      }
    }
    const valueTables = value.tables;
    if (valueTables && valueTables.length > 0) {
      if (offset === 0) {
        for (let i = 0; i < valueTables.length; i += 1) tables.push(valueTables[i]!);
      } else {
        for (let i = 0; i < valueTables.length; i += 1) {
          const table = valueTables[i]!;
          tables.push({
            ...table,
            markdownStart: table.markdownStart + offset,
            markdownEnd: table.markdownEnd + offset,
          });
        }
      }
    }
    if (value.markdown.length > 0) {
      chunks.push(value.markdown);
      offset += value.markdown.length;
    }
  }
  flushActive();
  return {
    markdown: chunks.join(''),
    sources,
    ...(paragraphs.length > 0 ? { paragraphs } : {}),
    ...(tables.length > 0 ? { tables } : {}),
  };
}

export function wrapMarkdown(value: MappedMarkdown, prefix: string, suffix = ''): MappedMarkdown {
  return {
    markdown: prefix + value.markdown + suffix,
    sources: shiftedSources(value.sources, prefix.length),
    ...(value.paragraphs ? { paragraphs: shiftedParagraphs(value.paragraphs, prefix.length) } : {}),
    ...(value.tables ? { tables: shiftedTables(value.tables, prefix.length) } : {}),
  };
}

/**
 * Apply a text transformation while retaining a map for every boundary in the input string.
 * `boundaryMap[n]` is the output offset immediately after consuming `n` input code units.
 */
export function transformMarkdown(
  value: MappedMarkdown,
  transform: (input: string) => {
    readonly markdown: string;
    readonly boundaryMap: readonly number[];
  }
): MappedMarkdown {
  const transformed = transform(value.markdown);
  if (transformed.boundaryMap.length !== value.markdown.length + 1) {
    throw new TypeError('Markdown transform returned an invalid boundary map');
  }
  const changed: number[] = [];
  if (value.sources.some((source) => source.completeBoundaries)) {
    for (let index = 1; index < transformed.boundaryMap.length; index += 1) {
      if (transformed.boundaryMap[index]! - transformed.boundaryMap[index - 1]! !== 1) {
        if (changed[changed.length - 1] !== index - 1) changed.push(index - 1);
        changed.push(index);
      }
    }
  }
  return {
    markdown: transformed.markdown,
    ...(value.tables
      ? {
          tables: value.tables.map((table) => ({
            ...table,
            markdownStart: transformed.boundaryMap[table.markdownStart]!,
            markdownEnd: transformed.boundaryMap[table.markdownEnd]!,
          })),
        }
      : {}),
    sources: value.sources.map((source) => ({
      ...source,
      markdownStart: transformed.boundaryMap[source.markdownStart]!,
      markdownEnd: transformed.boundaryMap[source.markdownEnd]!,
      markdownBoundaries: transformedBoundaries(source, transformed.boundaryMap, changed),
    })),
    ...(value.paragraphs
      ? {
          paragraphs: value.paragraphs.map((paragraph) => ({
            ...paragraph,
            ...(paragraph.markdownStart === undefined
              ? {}
              : { markdownStart: transformed.boundaryMap[paragraph.markdownStart]! }),
            ...(paragraph.markdownEnd === undefined
              ? {}
              : { markdownEnd: transformed.boundaryMap[paragraph.markdownEnd]! }),
          })),
        }
      : {}),
  };
}

export function withSourceParagraphs(
  value: MappedMarkdown,
  paragraphs: readonly MarkdownSourceParagraph[]
): MappedMarkdown {
  if (paragraphs.length === 0) return value;
  return { ...value, paragraphs: Object.freeze([...paragraphs]) };
}

export function preserveLeadingWhitespace(value: MappedMarkdown): MappedMarkdown {
  // The two spaces of a line break are Markdown's own, not text.
  const leadingLength = /^[ \t]+(?=[^ \t\n]|$)/.exec(value.markdown)?.[0].length ?? 0;
  if (leadingLength === 0) return value;
  return transformMarkdown(value, (input) => {
    let markdown = '';
    const boundaryMap = [0];
    for (let index = 0; index < input.length; index += 1) {
      markdown += index < leadingLength ? '\u00a0' : input[index]!;
      boundaryMap.push(markdown.length);
    }
    return { markdown, boundaryMap };
  });
}

export function escapeUnescapedTablePipes(value: MappedMarkdown): MappedMarkdown {
  return transformMarkdown(value, (input) => {
    let markdown = '';
    let precedingBackslashes = 0;
    const boundaryMap = [0];
    for (let index = 0; index < input.length; index += 1) {
      const character = input[index]!;
      if (character === '\\') {
        markdown += character;
        precedingBackslashes += 1;
      } else {
        if (character === '|' && precedingBackslashes % 2 === 0) markdown += '\\';
        markdown += character;
        precedingBackslashes = 0;
      }
      boundaryMap[index + 1] = markdown.length;
    }
    return { markdown, boundaryMap };
  });
}

export function replaceNewlinesWithHtmlBreaks(value: MappedMarkdown): MappedMarkdown {
  return transformMarkdown(value, (input) => {
    let markdown = '';
    const boundaryMap = [0];
    let index = 0;
    while (index < input.length) {
      if (input[index] !== '\n') {
        markdown += input[index]!;
        index += 1;
        boundaryMap[index] = markdown.length;
        continue;
      }
      const start = index;
      while (index < input.length && input[index] === '\n') index += 1;
      markdown += '<br>';
      for (let consumed = start + 1; consumed <= index; consumed += 1) {
        boundaryMap[consumed] = markdown.length;
      }
    }
    return { markdown, boundaryMap };
  });
}

export function indentContinuationLines(
  value: MappedMarkdown,
  indentation: string
): MappedMarkdown {
  return transformMarkdown(value, (input) => {
    let markdown = '';
    const boundaryMap = [0];
    for (let index = 0; index < input.length; index += 1) {
      const character = input[index]!;
      markdown += character;
      if (character === '\n') markdown += indentation;
      boundaryMap.push(markdown.length);
    }
    return { markdown, boundaryMap };
  });
}

export function quoteMarkdownLines(value: MappedMarkdown): MappedMarkdown {
  return transformMarkdown(value, (input) => {
    const prefixAt = (index: number): string =>
      index === input.length || input[index] === '\n' ? '>' : '> ';
    let markdown = prefixAt(0);
    const boundaryMap = [markdown.length];
    for (let index = 0; index < input.length; index += 1) {
      const character = input[index]!;
      markdown += character;
      if (character === '\n') markdown += prefixAt(index + 1);
      boundaryMap.push(markdown.length);
    }
    return { markdown, boundaryMap };
  });
}
