// Resolve language-selected font needs through the same cascade and slots as layout.
import type { OoxmlElement } from '../store/package/ooxml-tree.ts';
import { validFontFamily } from '../store/package/run-defaults.ts';
import {
  buildStyleCascadeTable,
  cascadeParagraphFormatting,
  cascadeRunProperties,
  type TableCellStyleFormatting,
  type StyleCascadeTable,
} from './style-cascade.ts';
import { piecesOfParagraph } from './field-projection.ts';
import { readTableStructure } from './semantic-table.ts';
import { styleForFontSlot } from './script-itemization.ts';
import type { ResolvedRunStyle, ThemeFonts } from './run-style.ts';
import { createFontFamilyTreeCache, fontScanChildrenReversed } from './font-family-tree-cache.ts';

interface ScanContext {
  readonly observeStyle?: (style: ResolvedRunStyle) => void;
  readonly key: string;
  readonly baseKey: string;
  readonly styles: StyleCascadeTable;
  readonly theme: ThemeFonts;
  readonly supplementalFamilies: ReadonlySet<string>;
  readonly cellStyle?: TableCellStyleFormatting;
  readonly depth: number;
}

/**
 * One string and one context per distinct cell scope. Every cell built its own key string
 * and context, and the subtree cache kept them, one per cell of every table.
 */
const cellContexts = new WeakMap<ScanContext, Map<string, ScanContext>>();
const MAX_CELL_CONTEXTS = 4096;

function cellContext(
  context: ScanContext,
  cellStyle: TableCellStyleFormatting | undefined
): ScanContext {
  const key = `${context.baseKey}|${context.depth + 1}|${JSON.stringify(cellStyle)}`;
  let known = cellContexts.get(context);
  if (!known) cellContexts.set(context, (known = new Map()));
  const cached = known.get(key);
  if (cached) return cached;
  const next = { ...context, depth: context.depth + 1, cellStyle, key };
  if (known.size < MAX_CELL_CONTEXTS) known.set(key, next);
  return next;
}

/**
 * Fast ASCII-only check for a plain paragraph: when a paragraph contains only typed runs
 * with pure ASCII text (code units <= 0x7f, no fields/symbols/embedded objects), no code
 * point can classify into the `eastAsia` font slot (even with `w:hint="eastAsia"`).
 */
function isPlainAsciiParagraph(node: OoxmlElement): boolean {
  const children = node.children;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.kind === 'textValue') continue;
    if (
      child.kind === 'paragraphProperties' ||
      child.kind === 'bookmarkStart' ||
      child.kind === 'bookmarkEnd' ||
      child.kind === 'commentRangeStart' ||
      child.kind === 'commentRangeEnd' ||
      child.kind === 'commentReference' ||
      child.kind === 'noteReference'
    ) {
      continue;
    }
    if (child.kind !== 'run') return false;
    const runChildren = child.children;
    for (let j = 0; j < runChildren.length; j += 1) {
      const grand = runChildren[j]!;
      if (grand.kind === 'runProperties' || grand.kind === 'tab' || grand.kind === 'hardBreak') {
        continue;
      }
      if (grand.kind !== 'text' && grand.kind !== 'deletedText') return false;
      const textChildren = grand.children;
      for (let k = 0; k < textChildren.length; k += 1) {
        const textNode = textChildren[k]!;
        if (textNode.kind !== 'textValue') return false;
        const val = textNode.value;
        for (let c = 0; c < val.length; c += 1) {
          if (val.charCodeAt(c) > 0x7f) return false;
        }
      }
    }
  }
  return true;
}

function inspectFontNode(node: OoxmlElement, context: ScanContext) {
  const { styles, theme, supplementalFamilies, depth } = context;
  if (node.kind === 'table') {
    const structure = readTableStructure(node, 468, depth, styles);
    const children = [];
    for (const row of structure?.rows ?? []) {
      for (const cell of row.cells) {
        const next = cellContext(context, cell.styleFormatting);
        for (const block of cell.blocks) children.push({ node: block, context: next });
      }
    }
    return { children: children.reverse() };
  }
  let families: Set<string> | undefined;
  if (
    node.kind === 'paragraph' &&
    (context.observeStyle !== undefined ||
      supplementalFamilies.size > 0 ||
      !isPlainAsciiParagraph(node))
  ) {
    const pPr = node.children.find((child) => child.kind === 'paragraphProperties');
    const inherited = cascadeParagraphFormatting(styles, pPr, context.cellStyle).runProperties;
    for (const piece of piecesOfParagraph(
      node,
      inherited,
      undefined,
      (base, direct) => cascadeRunProperties(base, direct, styles),
      undefined,
      undefined,
      'all-markup',
      undefined,
      undefined,
      theme
    )) {
      if (!piece.text) continue;
      context.observeStyle?.(styleForFontSlot(piece.style, piece.fontSlot));
      if (piece.fontSlot !== 'eastAsia' && !supplementalFamilies.has(piece.style.fontFamily ?? ''))
        continue;
      const family = validFontFamily(
        (piece.fontSlot === 'eastAsia' ? piece.style.fontFamilyEastAsia : piece.style.fontFamily) ??
          undefined
      );
      if (family) (families ??= new Set()).add(family);
    }
  }
  const next =
    node.localName === 'txbxContent'
      ? { ...context, cellStyle: undefined, key: `${context.baseKey}|${depth}|undefined` }
      : context;
  return {
    families: families ? [...families] : undefined,
    children: fontScanChildrenReversed(node, next),
  };
}

/** A live scanner, plus a warm-up for one long table a few rows at a time. */
export type EastAsianLanguageFontScanner = ((
  roots: readonly OoxmlElement[],
  stylesRoot: OoxmlElement | null,
  theme: ThemeFonts
) => readonly string[]) & {
  /**
   * Scan rows `[from, to)` of the top-level `table` into the cache a full read uses, with the
   * same cell scopes. Answers the row count, so a caller knows when it is done.
   */
  warmTableRows(
    table: OoxmlElement,
    from: number,
    to: number,
    stylesRoot: OoxmlElement | null,
    theme: ThemeFonts
  ): number;
};

/** Reusable discovery belongs to the live editor session that needs incremental updates. */
export function createEastAsianLanguageFontScanner(
  observeStyle?: (style: ResolvedRunStyle) => void
): EastAsianLanguageFontScanner {
  const scan = createFontFamilyTreeCache(inspectFontNode);
  let previousContext: ScanContext | undefined;
  let previousStylesRoot: OoxmlElement | null | undefined;
  const contextFor = (stylesRoot: OoxmlElement | null, theme: ThemeFonts): ScanContext => {
    if (!previousContext || previousStylesRoot !== stylesRoot || previousContext.theme !== theme) {
      const styles = buildStyleCascadeTable(stylesRoot, theme);
      previousStylesRoot = stylesRoot;
      previousContext = {
        observeStyle,
        key: `${styles.cacheToken}|0|undefined`,
        baseKey: styles.cacheToken,
        styles,
        theme,
        depth: 0,
        supplementalFamilies: new Set([
          ...Object.values(theme.majorSupplemental ?? {}),
          ...Object.values(theme.minorSupplemental ?? {}),
        ]),
      };
    }
    return previousContext;
  };
  const scanner = (
    roots: readonly OoxmlElement[],
    stylesRoot: OoxmlElement | null,
    theme: ThemeFonts
  ) => scan([...roots].reverse(), contextFor(stylesRoot, theme));
  return Object.assign(scanner, {
    warmTableRows(
      table: OoxmlElement,
      from: number,
      to: number,
      stylesRoot: OoxmlElement | null,
      theme: ThemeFonts
    ): number {
      const context = contextFor(stylesRoot, theme);
      // The same structure and cell scopes `inspectFontNode` gives a table at the top level.
      const rows = readTableStructure(table, 468, context.depth, context.styles)?.rows ?? [];
      for (const row of rows.slice(from, to)) {
        for (const cell of row.cells) scan(cell.blocks, cellContext(context, cell.styleFormatting));
      }
      return rows.length;
    },
  });
}

/** One-shot export discovery releases its subtree cache before layout allocates its live set. */
export function eastAsianLanguageFontFamilies(
  roots: readonly OoxmlElement[],
  stylesRoot: OoxmlElement | null,
  theme: ThemeFonts
): readonly string[] {
  return createEastAsianLanguageFontScanner()(roots, stylesRoot, theme);
}
