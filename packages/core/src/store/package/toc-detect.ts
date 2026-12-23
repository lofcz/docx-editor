// Bounded, inert detection of TOC fields: cross-paragraph complex fields (`w:fldChar`,
// §17.16.18, with `w:instrText`, §17.16.23) and simple fields (`w:fldSimple`, §17.16.19)
// whose instruction is `TOC` (§17.16.5.68).

import { childSplices } from './child-edits.ts';
import { isContentControl, isContentControlContent } from './content-control-walk.ts';
import {
  fldCharType,
  fldSimpleInstr,
  instrTextValue,
  isFldSimpleNode,
  isInstrTextNode,
} from './field-nodes.ts';
import { fieldsStayInside } from './field-reach.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from './ooxml-tree.ts';
import { MAX_INLINE_CONTAINER_DEPTH, nextInlineContainerDepth } from './ooxml-shared.ts';
import { FIELD, paragraphContentFlags } from './paragraph-content-flags.ts';
import {
  TOC_MAX_FIELD_NESTING,
  TOC_MAX_INSTRUCTION_CHARS,
  parseTocInstruction,
  type TocInstruction,
} from './toc-instruction.ts';
import { weakRefOf, type WeakRefOf } from './weak-ref.ts';

/** A table of contents found in a document, whether wrapped in an SDT or a bare field. */
export interface DetectedToc {
  /** Enclosing control id when it identifies one TOC, otherwise the begin fldChar id. */
  readonly id: string;
  readonly beginNodeId: string;
  readonly beginParagraphId: string;
  readonly endParagraphId: string;
  readonly resultParagraphIds: readonly string[];
  /** Direct parent whose paragraph children delimit the cached result. */
  readonly containerId: string;
  readonly contentControlId?: string;
  readonly instruction: TocInstruction;
}

interface OpenField {
  readonly beginNodeId: string;
  readonly beginParagraphId: string;
  readonly containerId: string;
  readonly contentControlId?: string;
  readonly instructionChunks: string[];
  readonly resultParagraphIds: string[];
  instructionLength: number;
  separated: boolean;
  separateNodeId?: string;
  separateParagraphId?: string;
  invalid: boolean;
}

function bodyOf(part: OoxmlPart): OoxmlElement | null {
  if (part.root.kind === 'body') return part.root;
  for (const child of part.root.children) {
    if (child.kind === 'body') return child;
  }
  return null;
}

/**
 * The instruction of a `w:fldSimple` TOC field (`CT_SimpleField`, §17.16.19), or null.
 * The `w:instr` attribute is read bounded and parsed, never evaluated.
 */
function simpleTocInstruction(node: OoxmlNode): TocInstruction | null {
  if (!isFldSimpleNode(node)) return null;
  const raw = fldSimpleInstr(node);
  return raw === undefined ? null : parseTocInstruction(raw);
}

const fieldTokensByParagraph = new WeakMap<OoxmlElement, readonly OoxmlNode[]>();
const fieldBoundaries = new WeakMap<OoxmlElement, boolean>();

/**
 * Whether a paragraph holds a field character or instruction, not only text and tabs.
 *
 * @internal
 */
export function holdsFieldBoundary(paragraph: OoxmlElement): boolean {
  if (!(paragraphContentFlags(paragraph) & FIELD)) return false;
  let holds = fieldBoundaries.get(paragraph);
  if (holds === undefined) {
    holds = fieldTokens(paragraph).some((token) => token.kind !== 'text' && token.kind !== 'tab');
    fieldBoundaries.set(paragraph, holds);
  }
  return holds;
}

function fieldTokens(paragraph: OoxmlElement): readonly OoxmlNode[] {
  const cached = fieldTokensByParagraph.get(paragraph);
  if (cached) return cached;
  const tokens: OoxmlNode[] = [];
  const walk = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue') return;
    if (depth >= MAX_INLINE_CONTAINER_DEPTH) return;
    if (
      fldCharType(node) !== null ||
      isInstrTextNode(node) ||
      node.kind === 'text' ||
      node.kind === 'tab' ||
      simpleTocInstruction(node) !== null
    ) {
      tokens.push(node);
      return;
    }
    const nextDepth = nextInlineContainerDepth(node, depth);
    for (const child of node.children) walk(child, nextDepth);
  };
  for (const child of paragraph.children) walk(child, 0);
  fieldTokensByParagraph.set(paragraph, tokens);
  return tokens;
}

interface TocFieldRange {
  readonly separateNodeId: string;
  readonly separateParagraphId: string;
  readonly endNodeId: string;
}
const fieldRanges = new WeakMap<DetectedToc, TocFieldRange>();
/** Internal inline boundaries, kept outside the public detection shape. */
export function tocFieldRange(toc: DetectedToc): TocFieldRange | undefined {
  return fieldRanges.get(toc);
}
const simpleFieldIds = new WeakMap<DetectedToc, string>();
/**
 * The `w:fldSimple` node id of a TOC written as a simple field, or undefined for a complex
 * field. A simple field holds its whole result inside one paragraph, so it has no
 * {@link tocFieldRange}. Store ops rewrite it as the equivalent complex field before they
 * change its result.
 *
 * @internal
 */
export function tocSimpleFieldId(toc: DetectedToc): string | undefined {
  return simpleFieldIds.get(toc);
}
type DetectedTocCandidate = Omit<DetectedToc, 'id'> &
  ({ readonly range: TocFieldRange } | { readonly simpleFieldId: string });
type ContainerTocResult = DetectedToc | DetectedTocCandidate;

const EMPTY_TOCS: readonly DetectedToc[] = Object.freeze([]);
const detectedTocsByContainer = new WeakMap<OoxmlElement, readonly DetectedToc[]>();

/**
 * Detect fields whose paragraphs share one direct container.
 *
 * A commit rebuilds the edited ancestor chain. Unchanged content-control containers retain
 * their identity, so their complete TOC answers remain reusable across part revisions.
 */
function detectTocsInContainer(
  container: OoxmlElement,
  contentControlId: string | undefined,
  depth: number
): readonly DetectedToc[] {
  const cached = detectedTocsByContainer.get(container);
  if (cached) return cached;
  const carried = carriedTocs(container, depth);
  if (carried) {
    detectedTocsByContainer.set(container, carried);
    return carried;
  }
  const stack: OpenField[] = [];
  let overflowDepth = 0;
  const completed: ContainerTocResult[] = [];

  const processParagraph = (paragraph: OoxmlElement): void => {
    for (const token of fieldTokens(paragraph)) {
      const simple = simpleTocInstruction(token);
      if (simple) {
        // A simple field inside another field's result is part of that result, as text is.
        if (stack.length === 0 && overflowDepth === 0) {
          completed.push({
            simpleFieldId: token.id,
            beginNodeId: token.id,
            beginParagraphId: paragraph.id,
            endParagraphId: paragraph.id,
            resultParagraphIds:
              token.kind !== 'textValue' && token.children.some((child) => child.kind === 'run')
                ? [paragraph.id]
                : [],
            containerId: container.id,
            ...(contentControlId ? { contentControlId } : {}),
            instruction: simple,
          });
          continue;
        }
        for (const open of stack) {
          if (open?.separated && open.resultParagraphIds.at(-1) !== paragraph.id) {
            open.resultParagraphIds.push(paragraph.id);
          }
        }
        continue;
      }
      // Cached text can share either boundary paragraph. Record it before the
      // end marker pops the field, without treating text after the field as a row.
      if (token.kind === 'text' || token.kind === 'tab') {
        for (const open of stack) {
          if (open?.separated && open.resultParagraphIds.at(-1) !== paragraph.id) {
            open.resultParagraphIds.push(paragraph.id);
          }
        }
        continue;
      }
      const type = fldCharType(token);
      if (type === 'begin') {
        if (overflowDepth > 0 || stack.length >= TOC_MAX_FIELD_NESTING) {
          overflowDepth += 1;
        } else {
          stack.push({
            beginNodeId: token.id,
            beginParagraphId: paragraph.id,
            containerId: container.id,
            contentControlId,
            instructionChunks: [],
            resultParagraphIds: [],
            instructionLength: 0,
            separated: false,
            invalid: false,
          });
        }
        continue;
      }

      // Retain only the supported nesting levels. A null placeholder per extra
      // begin makes every following text token scan an arbitrarily large stack.
      if (overflowDepth > 0) {
        if (type === 'end') overflowDepth -= 1;
        continue;
      }

      const field = stack[stack.length - 1];
      if (isInstrTextNode(token)) {
        if (field && !field.separated) {
          const chunk = instrTextValue(token);
          field.instructionLength += chunk.length;
          if (field.instructionLength > TOC_MAX_INSTRUCTION_CHARS) field.invalid = true;
          else field.instructionChunks.push(chunk);
        }
        continue;
      }
      if (type === 'separate') {
        if (field && !field.separated) {
          field.separated = true;
          field.separateNodeId = token.id;
          field.separateParagraphId = paragraph.id;
        }
        continue;
      }
      if (type !== 'end' || stack.length === 0) continue;

      const ended = stack.pop();
      if (
        ended &&
        ended.separated &&
        !ended.invalid &&
        ended.containerId === container.id &&
        ended.separateNodeId &&
        ended.separateParagraphId
      ) {
        const instruction = parseTocInstruction(ended.instructionChunks.join(''));
        if (instruction) {
          completed.push({
            range: {
              separateNodeId: ended.separateNodeId,
              separateParagraphId: ended.separateParagraphId,
              endNodeId: token.id,
            },
            beginNodeId: ended.beginNodeId,
            beginParagraphId: ended.beginParagraphId,
            endParagraphId: paragraph.id,
            resultParagraphIds: ended.resultParagraphIds,
            containerId: ended.containerId,
            ...(ended.contentControlId ? { contentControlId: ended.contentControlId } : {}),
            instruction,
          });
        }
      }
    }

    for (const field of stack) {
      if (
        field &&
        field.separated &&
        field.beginParagraphId !== paragraph.id &&
        field.containerId === container.id &&
        field.resultParagraphIds.at(-1) !== paragraph.id
      ) {
        field.resultParagraphIds.push(paragraph.id);
      }
    }
  };

  for (const child of container.children) {
    if (child.kind === 'paragraph') {
      // Outside a field, a paragraph of plain text changes nothing: its text only joins an
      // open field's result. Skipping it keeps a long body's walk cheap after each edit.
      if (stack.length > 0 || holdsFieldBoundary(child)) processParagraph(child);
      continue;
    }
    if (isContentControl(child)) completed.push(...tocsInControl(child, depth));
  }

  const controlCounts = new Map<string, number>();
  for (const toc of completed) {
    if (!('id' in toc) && toc.contentControlId) {
      controlCounts.set(toc.contentControlId, (controlCounts.get(toc.contentControlId) ?? 0) + 1);
    }
  }
  const result = completed.map((toc): DetectedToc => {
    if ('id' in toc) return toc;
    const { range, simpleFieldId, ...candidate } = {
      range: undefined,
      simpleFieldId: undefined,
      ...toc,
    };
    const detected: DetectedToc = {
      ...candidate,
      id:
        toc.contentControlId && controlCounts.get(toc.contentControlId) === 1
          ? toc.contentControlId
          : toc.beginNodeId,
    };
    if (range) fieldRanges.set(detected, range);
    if (simpleFieldId) simpleFieldIds.set(detected, simpleFieldId);
    return detected;
  });
  const immutable = result.length > 0 ? Object.freeze(result) : EMPTY_TOCS;
  detectedTocsByContainer.set(container, immutable);
  rememberDetection(container, immutable);
  return immutable;
}

function tocsInControl(control: OoxmlElement, depth: number): readonly DetectedToc[] {
  if (depth >= TOC_MAX_FIELD_NESTING) return EMPTY_TOCS;
  const tocs: DetectedToc[] = [];
  for (const content of control.children) {
    if (!isContentControlContent(content)) continue;
    tocs.push(...detectTocsInContainer(content, control.id, depth + 1));
  }
  return tocs;
}

/** A container's last detection per id: an edit makes a new container that keeps its id. */
const lastDetections = new Map<
  string,
  { children: WeakRefOf<readonly OoxmlNode[]>; tocs: readonly DetectedToc[] }
>();
const MAX_LAST_DETECTIONS = 32;

function rememberDetection(container: OoxmlElement, tocs: readonly DetectedToc[]): void {
  lastDetections.delete(container.id);
  lastDetections.set(container.id, { children: weakRefOf(container.children), tocs });
  if (lastDetections.size > MAX_LAST_DETECTIONS)
    lastDetections.delete(lastDetections.keys().next().value!);
}

/** Whether a table of contents of `container` is open where its child `at` stands. */
function standsInToc(
  container: OoxmlElement,
  children: readonly OoxmlNode[],
  at: number,
  tocs: readonly DetectedToc[]
): boolean {
  let above = at - 1;
  while (above >= 0 && children[above]!.kind !== 'paragraph') above -= 1;
  const id = children[above]?.id;
  return (
    id !== undefined &&
    tocs.some(
      (toc) =>
        toc.containerId === container.id &&
        toc.endParagraphId !== id &&
        (toc.beginParagraphId === id || toc.resultParagraphIds.includes(id))
    )
  );
}

/** A child that neither starts nor ends a table of contents, nor holds a whole one. */
function holdsNoToc(child: OoxmlNode, depth: number): boolean {
  if (child.kind === 'paragraph') return fieldsStayInside(child);
  return !isContentControl(child) || tocsInControl(child, depth).length === 0;
}

/**
 * The previous answer for a container whose edit cannot have changed it. The fields of every
 * paragraph that came, went or changed stay inside it. A control that changed holds the same
 * tables. A table of contents lists its paragraphs by id, so inside one a paragraph can change,
 * but none can come or go.
 */
function carriedTocs(container: OoxmlElement, depth: number): readonly DetectedToc[] | undefined {
  const last = lastDetections.get(container.id);
  const previous = last?.children.deref();
  if (!last || !previous) return undefined;
  const { children } = container;
  for (const { from, to, nextFrom, nextTo } of childSplices(previous, children)) {
    const [old, now] = [previous.slice(from, to), children.slice(nextFrom, nextTo)];
    const sameIds =
      old.length === now.length &&
      old.every(({ id, kind }, at) => id === now[at]!.id && kind === now[at]!.kind);
    const keeps = sameIds
      ? now.every((child, at) => {
          const before = old[at]!;
          if (!isContentControl(child) || !isContentControl(before))
            return holdsNoToc(before, depth) && holdsNoToc(child, depth);
          const tocs = tocsInControl(child, depth);
          const were = tocsInControl(before, depth);
          return tocs.length === were.length && tocs.every((toc, index) => toc === were[index]);
        })
      : [...old, ...now].every((child) => holdsNoToc(child, depth)) &&
        !standsInToc(container, previous, from, last.tocs);
    if (!keeps) return undefined;
  }
  rememberDetection(container, last.tocs);
  return last.tocs;
}

/** Memoized per immutable part identity for repeated reads within one revision. */
const detectBodyTocsCache = new WeakMap<OoxmlPart, readonly DetectedToc[]>();

/** Discover refreshable body TOCs without evaluating any field instruction. */
export function detectBodyTocs(part: OoxmlPart): readonly DetectedToc[] {
  const cached = detectBodyTocsCache.get(part);
  if (cached) return cached;
  const body = bodyOf(part);
  const result = body ? detectTocsInContainer(body, undefined, 0) : EMPTY_TOCS;
  detectBodyTocsCache.set(part, result);
  return result;
}

/**
 * Whether a paragraph opens, closes or holds the result of a body TOC.
 *
 * @internal
 */
export function inBodyToc(part: OoxmlPart, paragraphId: string): boolean {
  const tocs = detectBodyTocs(part);
  if (!tocs.length) return false;
  return tocs.some(
    (toc) =>
      toc.beginParagraphId === paragraphId ||
      toc.endParagraphId === paragraphId ||
      toc.resultParagraphIds.includes(paragraphId)
  );
}

/** Locate the table of contents containing a position, or null. */
export function findDetectedToc(tocs: readonly DetectedToc[], tocId: string): DetectedToc | null {
  return tocs.find((toc) => toc.id === tocId) ?? null;
}
