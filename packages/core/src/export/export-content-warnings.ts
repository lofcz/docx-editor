import { unsupportedStyleSeparator } from './style-separator-warnings.ts';
import { stylesPartOf } from '../store/package/ooxml-indexes.ts';
// Source diagnostics for content that never reaches a semantic layout record.
import {
  resolveNotesPart,
  type HeadlessDocumentView,
  type OoxmlNode,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import {
  emptyNamespaceScope,
  namespaceScopeForNode,
  isMcAlternateContent,
  resolveRunLevelMcAtom,
  projectRunLevelMcDrawing,
  DEFAULT_DRAWING_PROJECTION_LIMITS,
  DEFAULT_SUPPORTED_MC_REQUIRES,
  selectedRunLevelMcBranch,
  MAX_PART_SCAN_ELEMENTS,
} from '../store/package/drawing-projection.ts';
import { MAX_XML_DEPTH } from '../store/package/ooxml-drawing-rules.ts';
import { isLegacyVmlAtom, projectLegacyVml } from '../store/package/legacy-vml-projection.ts';

/** Source content that cannot be certified by the layout snapshot. @public */
export interface ExportContentWarning {
  /**
   * Content outside a supported layout subset stays preserved in the DOCX.
   * `hyphenation-patterns-unavailable`: the settings part turns on `w:autoHyphenation`
   * (ECMA-376 Part 1, §17.15.1.10, `CT_OnOff`), but the patterns of a language that layout needed
   * failed to load or did not load by the export resource time limit.
   * `page-fault`: a page could not be filled by the rules, so it gave up some of them.
   */
  readonly code:
    | 'legacy-textbox'
    | 'legacy-drawing'
    | 'scan-limit'
    | 'unsupported-style-separator'
    | 'hyphenation-patterns-unavailable'
    | 'page-fault';
  /** Package part containing the content, or where the bounded scan stopped. */
  readonly partName: string;
}

const cache = new WeakMap<
  OoxmlNode,
  { stylesPart: OoxmlPart | undefined; codes: readonly ExportContentWarning['code'][] }
>();
interface SubtreeInspectMemo {
  readonly partName: string;
  readonly depth: number;
  readonly mcSelected: boolean;
  readonly scope: ReturnType<typeof emptyNamespaceScope>;
  readonly visited: number;
  readonly codes: readonly ExportContentWarning['code'][];
}
const NO_WARNING_CODES: readonly ExportContentWarning['code'][] = Object.freeze([]);
const subtreeInspectCache = new WeakMap<OoxmlNode, SubtreeInspectMemo>();
const SHARED_EMPTY_NAMESPACE_SCOPE = emptyNamespaceScope();
type NamespaceScope = ReturnType<typeof emptyNamespaceScope>;
const derivedScopeCache = new WeakMap<
  NamespaceScope,
  WeakMap<readonly unknown[], NamespaceScope>
>();

function cachedNamespaceScopeForNode(
  inherited: NamespaceScope,
  node: Exclude<OoxmlNode, { kind: 'textValue' }>
): NamespaceScope {
  const bindings = node.namespaceBindings;
  if (bindings.length === 0) return inherited;
  let byBindings = derivedScopeCache.get(inherited);
  if (!byBindings) {
    byBindings = new WeakMap();
    derivedScopeCache.set(inherited, byBindings);
  }
  let resolved = byBindings.get(bindings);
  if (!resolved) {
    resolved = namespaceScopeForNode(inherited, node);
    byBindings.set(bindings, resolved);
  }
  return resolved;
}
const legacyGraphics = new Set([
  'shape',
  'rect',
  'roundrect',
  'oval',
  'line',
  'group',
  'arc',
  'curve',
  'polyline',
  'image',
]);

function inspectSubtreeRecursive(
  node: OoxmlNode,
  inherited: ReturnType<typeof emptyNamespaceScope>,
  depth: number,
  mcSelected: boolean,
  partName: string,
  state: { visited: number; scanLimit: boolean },
  codes: Set<ExportContentWarning['code']>
): void {
  if (state.scanLimit) return;
  if (depth > MAX_XML_DEPTH || state.visited + 1 > MAX_PART_SCAN_ELEMENTS) {
    codes.add('scan-limit');
    state.scanLimit = true;
    return;
  }
  if (node.kind === 'textValue') {
    state.visited += 1;
    return;
  }
  const memoizable = node.kind === 'paragraph' || node.kind === 'table' || node.kind === 'tableRow';
  if (memoizable) {
    const cached = subtreeInspectCache.get(node);
    if (
      cached &&
      cached.partName === partName &&
      cached.depth === depth &&
      cached.mcSelected === mcSelected &&
      cached.scope === inherited &&
      state.visited + cached.visited <= MAX_PART_SCAN_ELEMENTS
    ) {
      state.visited += cached.visited;
      for (let i = 0; i < cached.codes.length; i += 1) codes.add(cached.codes[i]!);
      return;
    }
  }
  const startVisited = state.visited;
  const localCodes = memoizable ? new Set<ExportContentWarning['code']>() : codes;
  if (++state.visited > MAX_PART_SCAN_ELEMENTS) {
    codes.add('scan-limit');
    state.scanLimit = true;
    return;
  }
  if (state.visited + node.children.length > MAX_PART_SCAN_ELEMENTS) {
    codes.add('scan-limit');
    state.scanLimit = true;
    return;
  }
  const scope = cachedNamespaceScopeForNode(inherited, node);
  const alternateContent = isMcAlternateContent(node) ? node : undefined;
  if (alternateContent) {
    if (!resolveRunLevelMcAtom(alternateContent, scope).drawing) {
      const projection = projectRunLevelMcDrawing(alternateContent, {
        ownerPartName: partName,
        namespaceScope: scope,
        supportedMcRequires: DEFAULT_SUPPORTED_MC_REQUIRES,
        limits: DEFAULT_DRAWING_PROJECTION_LIMITS,
      });
      if (projection) {
        const story = projection.textboxStory?.content;
        if (story)
          inspectSubtreeRecursive(story, scope, depth + 1, false, partName, state, localCodes);
      } else {
        const selected = selectedRunLevelMcBranch(alternateContent, scope);
        if (selected.refused) localCodes.add('scan-limit');
        if (selected.branch)
          inspectSubtreeRecursive(
            selected.branch,
            scope,
            depth + 1,
            true,
            partName,
            state,
            localCodes
          );
      }
    }
  } else if (!mcSelected && isLegacyVmlAtom(node)) {
    const story = projectLegacyVml(node, partName)?.textboxStory?.content;
    if (story)
      inspectSubtreeRecursive(story, scope, depth + 1, mcSelected, partName, state, localCodes);
  } else if (
    node.namespaceUri === 'urn:schemas-microsoft-com:vml' &&
    node.localName === 'textbox'
  ) {
    localCodes.add('legacy-textbox');
  } else {
    if (
      node.namespaceUri === 'urn:schemas-microsoft-com:vml' &&
      legacyGraphics.has(node.localName) &&
      !node.children.some(
        (child) =>
          child.kind !== 'textValue' &&
          child.namespaceUri === 'urn:schemas-microsoft-com:vml' &&
          child.localName === 'textbox'
      )
    ) {
      localCodes.add('legacy-drawing');
    }
    for (let i = 0; i < node.children.length; i += 1) {
      inspectSubtreeRecursive(
        node.children[i]!,
        scope,
        depth + 1,
        mcSelected,
        partName,
        state,
        localCodes
      );
      if (state.scanLimit) break;
    }
  }
  if (memoizable) {
    if (localCodes.size > 0) for (const code of localCodes) codes.add(code);
    if (!state.scanLimit) {
      subtreeInspectCache.set(node, {
        partName,
        depth,
        mcSelected,
        scope: inherited,
        visited: state.visited - startVisited,
        codes: localCodes.size === 0 ? NO_WARNING_CODES : Object.freeze([...localCodes]),
      });
    }
  }
}

function inspectPart(
  part: OoxmlPart,
  stylesPart?: OoxmlPart
): readonly ExportContentWarning['code'][] {
  const cached = cache.get(part.root);
  if (cached && cached.stylesPart === stylesPart) return cached.codes;
  const codes = new Set<ExportContentWarning['code']>();
  const state = { visited: 0, scanLimit: false };
  inspectSubtreeRecursive(
    part.root,
    SHARED_EMPTY_NAMESPACE_SCOPE,
    0,
    false,
    part.name,
    state,
    codes
  );
  const result = Object.freeze([...codes]);
  cache.set(part.root, { stylesPart, codes: result });
  return result;
}

/** @internal */
export function collectExportContentWarnings(
  view: HeadlessDocumentView
): readonly ExportContentWarning[] {
  const parts = new Set([view.part()]);
  for (const section of view.headerFooterPartsBySection()) {
    for (const slots of [section.headers, section.footers]) {
      for (const part of slots.values()) parts.add(part);
    }
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const part = resolveNotesPart(view.currentPackage(), kind);
    if (part) parts.add(part);
  }
  return Object.freeze(
    [...parts].flatMap((part) =>
      [
        ...inspectPart(part, stylesPartOf(view.currentPackage())),
        ...(unsupportedStyleSeparator(view, part) ? ['unsupported-style-separator' as const] : []),
      ].map((code) => Object.freeze({ code, partName: part.name }))
    )
  );
}
