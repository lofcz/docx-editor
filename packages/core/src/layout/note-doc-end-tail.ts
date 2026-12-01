// Memoized docEnd endnote tail reuse and per-mark reprojection cache for note pagination.

import { pageRefsEqual, type PageRefHit } from './note-ref-hit.ts';
import type { NoteMarkContext } from './note-projection.ts';
import type { BlockFragmentRecord, PageRecord } from './semantic-records.ts';

export interface DocEndTailMemo<Reason> {
  readonly marks: NoteMarkContext;
  readonly refs: readonly PageRefHit[];
  readonly bodyPageCount: number;
  readonly hostIndex: number;
  readonly hostInputPage: PageRecord;
  readonly hostAttachedPage: PageRecord;
  readonly overflowPages: readonly PageRecord[];
  readonly reasons: readonly Reason[];
}

export interface DocEndTailCapture {
  readonly hostIdx: number;
  readonly hostInputPage: PageRecord;
  readonly reasonsBefore: number;
  readonly prefixPages: readonly PageRecord[];
}

export function applyCachedDocEndTail<Reason>(
  cachedTail: DocEndTailMemo<Reason> | undefined,
  noteMarks: NoteMarkContext,
  bodyPageCount: number,
  hostIdx: number,
  hostInputPage: PageRecord,
  endnotesDoc: readonly PageRefHit[],
  pages: PageRecord[],
  reasons: Reason[]
): boolean {
  if (
    !cachedTail ||
    cachedTail.marks !== noteMarks ||
    cachedTail.bodyPageCount !== bodyPageCount ||
    cachedTail.hostIndex !== hostIdx ||
    cachedTail.hostInputPage !== hostInputPage ||
    !pageRefsEqual(endnotesDoc, cachedTail.refs)
  ) {
    return false;
  }
  pages[hostIdx] = cachedTail.hostAttachedPage;
  for (let i = 0; i < cachedTail.overflowPages.length; i += 1) {
    pages.push(cachedTail.overflowPages[i]!);
  }
  for (let i = 0; i < cachedTail.reasons.length; i += 1) {
    reasons.push(cachedTail.reasons[i]!);
  }
  return true;
}

export function buildDocEndTailMemo<Reason>(
  capture: DocEndTailCapture,
  noteMarks: NoteMarkContext,
  endnotesDoc: readonly PageRefHit[],
  bodyPageCount: number,
  pages: readonly PageRecord[],
  reasons: readonly Reason[]
): DocEndTailMemo<Reason> | undefined {
  if (pages.length <= capture.hostIdx) return undefined;
  for (let i = 0; i < capture.hostIdx; i += 1) {
    if (pages[i] !== capture.prefixPages[i]) return undefined;
  }
  return {
    marks: noteMarks,
    refs: endnotesDoc,
    bodyPageCount,
    hostIndex: capture.hostIdx,
    hostInputPage: capture.hostInputPage,
    hostAttachedPage: pages[capture.hostIdx]!,
    overflowPages: pages.slice(capture.hostIdx + 1),
    reasons: reasons.slice(capture.reasonsBefore),
  };
}

export interface DocEndTailMemoHolder<Reason> {
  docEndTail?: DocEndTailMemo<Reason>;
}

export function attachDocEndWithMemo<Reason>(input: {
  pages: PageRecord[];
  pageCountBeforeOverflow: number;
  endnotesDoc: readonly PageRefHit[];
  memo: DocEndTailMemoHolder<Reason> | null;
  canMemo: boolean;
  hostIdx: number;
  noteMarks: NoteMarkContext;
  reasons: Reason[];
  placeEndnotes: (pages: PageRecord[], hostIdx: number) => PageRecord[];
  resettleAndFinalize: (
    pages: PageRecord[],
    reusedDocEndTail: boolean,
    onBeforeFinalize: (restacked: PageRecord[]) => void
  ) => PageRecord[];
}): PageRecord[] {
  const {
    pageCountBeforeOverflow,
    endnotesDoc,
    memo,
    canMemo,
    hostIdx,
    noteMarks,
    reasons,
    placeEndnotes,
    resettleAndFinalize,
  } = input;
  let pages = input.pages;
  let reusedDocEndTail = false;
  let docEndCapture: DocEndTailCapture | null = null;
  if (endnotesDoc.length > 0 && pages.length > 0) {
    const hostInputPage = pages[hostIdx]!;
    if (
      canMemo &&
      memo &&
      applyCachedDocEndTail(
        memo.docEndTail,
        noteMarks,
        pageCountBeforeOverflow,
        hostIdx,
        hostInputPage,
        endnotesDoc,
        pages,
        reasons
      )
    ) {
      reusedDocEndTail = true;
    } else {
      const reasonsBefore = reasons.length;
      const prefixPages = canMemo ? pages.slice(0, hostIdx) : [];
      pages = placeEndnotes(pages, hostIdx);
      if (canMemo) docEndCapture = { hostIdx, hostInputPage, reasonsBefore, prefixPages };
    }
  }
  const captureTail = (currentPages: readonly PageRecord[]): void => {
    if (!docEndCapture || !memo) return;
    const nextTail = buildDocEndTailMemo(
      docEndCapture,
      noteMarks,
      endnotesDoc,
      pageCountBeforeOverflow,
      currentPages,
      reasons
    );
    if (nextTail) memo.docEndTail = nextTail;
  };
  if (pages.length !== pageCountBeforeOverflow) {
    return resettleAndFinalize(pages, reusedDocEndTail, captureTail);
  }
  captureTail(pages);
  return pages;
}

const blocksNoteNavMemos = new WeakMap<readonly BlockFragmentRecord[], boolean>();

export function blocksCarryNoteNav(blocks: readonly BlockFragmentRecord[]): boolean {
  const cached = blocksNoteNavMemos.get(blocks);
  if (cached !== undefined) return cached;
  let found = false;
  const visit = (list: readonly BlockFragmentRecord[]): void => {
    for (const block of list) {
      if (found) return;
      if (block.kind === 'paragraph') {
        for (const line of block.lines) {
          for (const span of line.spans) {
            if (span.projected && span.noteNav?.direction === 'to-note') {
              found = true;
              return;
            }
          }
        }
        continue;
      }
      for (const row of block.rows) {
        for (const cell of row.cells) visit(cell.blocks);
      }
    }
  };
  visit(blocks);
  blocksNoteNavMemos.set(blocks, found);
  return found;
}

const reprojectedBlocksByMarks = new WeakMap<
  NoteMarkContext,
  WeakMap<readonly BlockFragmentRecord[], readonly BlockFragmentRecord[]>
>();

export function cachedReprojectedBlocks(
  noteMarks: NoteMarkContext,
  fragments: readonly BlockFragmentRecord[],
  compute: () => readonly BlockFragmentRecord[]
): readonly BlockFragmentRecord[] {
  let byFragments = reprojectedBlocksByMarks.get(noteMarks);
  if (!byFragments) {
    byFragments = new WeakMap();
    reprojectedBlocksByMarks.set(noteMarks, byFragments);
  }
  let result = byFragments.get(fragments);
  if (result === undefined) {
    result = compute();
    byFragments.set(fragments, result);
    if (result !== fragments) byFragments.set(result, result);
  }
  return result;
}
