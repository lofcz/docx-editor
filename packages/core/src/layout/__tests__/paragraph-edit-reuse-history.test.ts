// The earlier lines of long w:p (CT_P, ECMA-376 Part 1 §17.3.1.22) on one
// editing surface. Edits insert text into a run (w:r, CT_R, §17.3.2.25)
// through tree ops, so Undo gives back the earlier nodes. The box of a
// paragraph holds its lines from pass to pass, and the next edit goes on from
// them. After each edit the layout must equal a fresh layout.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument, type PageGeometry } from '../index.ts';
import { createSessionBreakCache } from '../layout-cache.ts';
import { editedParagraphTestRecorder } from '../paragraph-edit-reuse.ts';
import type { TextMeasurer } from '../semantic-records.ts';
import { storyBlocks } from '../story-roots.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const GEOMETRY: PageGeometry = {
  width: 420,
  height: 360,
  margin: { top: 30, right: 30, bottom: 30, left: 30 },
};
const measurer: TextMeasurer = {
  measure(text, style) {
    let width = 0;
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i);
      width += code === 32 ? 2.5 : 3 + (code % 7) * 0.75;
    }
    return width * (style.fontSizePt / 11) + text.length * style.characterSpacingPt;
  },
  lineMetrics(style) {
    const height = 14 * (style.fontSizePt / 11);
    return { height, baseline: height * 0.8 };
  },
};

const paragraph = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const LONG = 'service level credit notice of the period report '.repeat(60);

function documentOf(body: string): OoxmlPart {
  const result = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/xml',
  });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

function type(part: OoxmlPart, paragraphId: string, offset: number): OoxmlPart {
  const edit = applyTreeOp(part, { op: 'insertText', paragraphId, offset, text: 'q' });
  if (!edit.ok) throw new Error(edit.reason);
  return edit.part;
}

/** A surface that lays out each revision and counts the lines it keeps. */
function surface() {
  const cache = createSessionBreakCache<never>();
  const session = createLayoutSession();
  const log = editedParagraphTestRecorder();
  return {
    /** Lays out `part` on the surface, checks it, and returns the lines kept. */
    layout(part: OoxmlPart, label: string): number {
      const before = log.kept;
      expect(
        layoutSemanticDocument(part, 0, { measurer, geometry: GEOMETRY, cache, session }).pages,
        label
      ).toEqual(layoutSemanticDocument(part, 0, { measurer, geometry: GEOMETRY }).pages);
      return log.kept - before;
    },
    dispose: () => log.dispose(),
  };
}

describe('the lines of edited long paragraphs', () => {
  test('the first key after Undo keeps the earlier lines', () => {
    const view = surface();
    try {
      let part = documentOf(paragraph('opening') + paragraph(LONG) + paragraph('closing'));
      const id = storyBlocks(part)[1]!.id;
      const history = [part];
      view.layout(part, 'open');
      // Three keys on the third line.
      for (let i = 0; i < 3; i++) {
        part = type(part, id, 200 + i);
        history.push(part);
        view.layout(part, `key ${i}`);
      }
      // Undo three times: each pass reads the earlier lines from the cache.
      for (let i = 2; i >= 0; i--) view.layout(history[i]!, `undo to ${i}`);
      // A key near the end compares with the revision after Undo, not with
      // the revision that has the keys on the third line.
      expect(
        view.layout(type(history[0]!, id, LONG.length - 10), 'key after Undo')
      ).toBeGreaterThan(30);
    } finally {
      view.dispose();
    }
  });

  test('each key keeps lines when garbage collection drops the earlier revisions', () => {
    const view = surface();
    try {
      // A paste gives a short paragraph its long text. No history keeps the
      // earlier revisions, and a collection runs before each layout.
      const start = documentOf(paragraph('start ') + paragraph('closing'));
      const id = storyBlocks(start)[0]!.id;
      const pasted = applyTreeOp(start, {
        op: 'insertText',
        paragraphId: id,
        offset: 6,
        text: LONG,
      });
      if (!pasted.ok) throw new Error(pasted.reason);
      let part = pasted.part;
      view.layout(part, 'paste');
      const kept: number[] = [];
      for (let i = 0; i < 5; i++) {
        part = type(part, id, 6 + LONG.length - 10 + i);
        Bun.gc(true);
        kept.push(view.layout(part, `key ${i}`));
      }
      expect(kept.every((count) => count > 30)).toBe(true);
    } finally {
      view.dispose();
    }
  });
});
