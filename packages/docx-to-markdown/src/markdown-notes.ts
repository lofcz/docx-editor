import {
  forEachSemanticStory,
  type BlockFragmentRecord,
  type PageRecord,
  type SemanticLayout,
} from '@docx-editor.dev/core/layout';

export interface NoteProjection {
  readonly kind: 'footnote' | 'endnote';
  readonly blocks: BlockFragmentRecord[];
}

export interface NoteStoryIndexes {
  readonly document: ReadonlyMap<string, NoteProjection>;
  readonly byPage: ReadonlyMap<PageRecord, ReadonlyMap<string, NoteProjection>>;
}

export const EMPTY_NOTE_STORIES: ReadonlyMap<string, NoteProjection> = new Map();
const EMPTY_SCOPE_IDS: readonly string[] = Object.freeze([]);
const pageNoteScopeIdsCache = new WeakMap<PageRecord, readonly string[]>();

function collectBlockNoteScopeIds(
  blocks: readonly BlockFragmentRecord[],
  out: string[],
  seen: Set<string>
): void {
  for (let i = 0; i < blocks.length; i += 1) {
    const block = blocks[i]!;
    if (block.kind === 'paragraph') {
      const lines = block.lines;
      for (let l = 0; l < lines.length; l += 1) {
        const spans = lines[l]!.spans;
        for (let s = 0; s < spans.length; s += 1) {
          const nav = spans[s]!.noteNav;
          if (nav !== undefined && nav.direction === 'to-note' && !seen.has(nav.scopeId)) {
            seen.add(nav.scopeId);
            out.push(nav.scopeId);
          }
        }
      }
    } else {
      const rows = block.rows;
      for (let r = 0; r < rows.length; r += 1) {
        const cells = rows[r]!.cells;
        for (let c = 0; c < cells.length; c += 1) {
          collectBlockNoteScopeIds(cells[c]!.blocks, out, seen);
        }
      }
    }
  }
}

function pageNoteScopeIds(page: PageRecord): readonly string[] {
  const cached = pageNoteScopeIdsCache.get(page);
  if (cached !== undefined) return cached;
  const out: string[] = [];
  const seen = new Set<string>();
  collectBlockNoteScopeIds(page.fragments, out, seen);
  if (page.header) collectBlockNoteScopeIds(page.header.fragments, out, seen);
  if (page.footer) collectBlockNoteScopeIds(page.footer.fragments, out, seen);
  if (page.footnotes) {
    if (page.footnotes.separator)
      collectBlockNoteScopeIds(page.footnotes.separator.fragments, out, seen);
    if (page.footnotes.continuationNotice)
      collectBlockNoteScopeIds(page.footnotes.continuationNotice.fragments, out, seen);
    for (let i = 0; i < page.footnotes.notes.length; i += 1) {
      collectBlockNoteScopeIds(page.footnotes.notes[i]!.fragments, out, seen);
    }
  }
  if (page.endnotes) {
    if (page.endnotes.separator)
      collectBlockNoteScopeIds(page.endnotes.separator.fragments, out, seen);
    if (page.endnotes.continuationNotice)
      collectBlockNoteScopeIds(page.endnotes.continuationNotice.fragments, out, seen);
    for (let i = 0; i < page.endnotes.notes.length; i += 1) {
      collectBlockNoteScopeIds(page.endnotes.notes[i]!.fragments, out, seen);
    }
  }
  const result = out.length === 0 ? EMPTY_SCOPE_IDS : Object.freeze(out);
  pageNoteScopeIdsCache.set(page, result);
  return result;
}

export function buildNoteStoryIndexes(layout: SemanticLayout): NoteStoryIndexes {
  const document = new Map<string, NoteProjection>();
  const byPage = new Map<PageRecord, Map<string, NoteProjection>>();
  const append = (
    target: Map<string, NoteProjection>,
    scopeId: string,
    story: 'footnote' | 'endnote',
    blocks: readonly BlockFragmentRecord[]
  ): void => {
    const entry = target.get(scopeId) ?? { kind: story, blocks: [] };
    entry.blocks.push(...blocks);
    target.set(scopeId, entry);
  };
  forEachSemanticStory(layout, ({ page, story, host, noteScopeId }) => {
    if (noteScopeId === null || (story !== 'footnote' && story !== 'endnote')) return;
    append(document, noteScopeId, story, host.fragments);
    let pageNotes = byPage.get(page);
    if (!pageNotes) {
      pageNotes = new Map();
      byPage.set(page, pageNotes);
    }
    append(pageNotes, noteScopeId, story, host.fragments);
  });
  return { document, byPage };
}

export function buildNoteLabels(layout: SemanticLayout): Map<string, string> {
  const labels = new Map<string, string>();
  const pages = layout.pages;
  for (let i = 0; i < pages.length; i += 1) {
    const scopeIds = pageNoteScopeIds(pages[i]!);
    for (let j = 0; j < scopeIds.length; j += 1) {
      const scopeId = scopeIds[j]!;
      if (!labels.has(scopeId)) {
        labels.set(scopeId, String(labels.size + 1));
      }
    }
  }
  return labels;
}
