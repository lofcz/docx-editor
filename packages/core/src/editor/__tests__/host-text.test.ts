// Text that the host writes and draws itself: a search, a replacement and a drop leave it alone.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { createDocumentSearch } from '../document-search.ts';
import { dropPointAt, keepOutOfHostText } from '../host-text.ts';
import type { SurfacePointHit } from '../surface-pointer.ts';
import { mount } from './replace-all-matches-fixture.ts';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

test('a search does not find the host text, and Replace all leaves it', () => {
  const { editor, dispose } = mount(
    paragraph('lesson goals') + paragraph('a lesson') + paragraph('the lesson, a lesson')
  );
  try {
    const search = createDocumentSearch(editor);
    const [heading] = editor.findMatches('goals').map(({ blockId }) => blockId);
    expect(search.find('lesson')).toHaveLength(4);
    const release = keepOutOfHostText(editor, (id) => id === heading);
    expect(search.find('lesson')).toHaveLength(3);
    expect(search.replaceAll('hour')).toMatchObject({
      ok: true,
      replacements: { replaced: 3, skipped: 0 },
    });
    expect(editor.findMatches('lesson goals')).toHaveLength(1);
    expect(editor.findMatches('hour')).toHaveLength(3);
    release();
    expect(search.find('lesson')).toHaveLength(1);
  } finally {
    dispose();
  }
});

test('a drop on the host text lands on the next line that takes text', () => {
  const { editor, dispose } = mount(paragraph('heading') + paragraph('goal'));
  try {
    const [heading, goal] = ['heading', 'goal'].map((text) => editor.findMatches(text)[0]!.blockId);
    // The heading stands from 0 to 30 pixels, the goal below it.
    const surface = {
      pointAt: (x: number, y: number) =>
        y > 60
          ? null
          : ({
              hit: { position: { paragraphId: y < 30 ? heading! : goal!, offset: x } },
            } as SurfacePointHit),
    };
    const at = (y: number) => dropPointAt(surface, 5, y)?.hit.position.paragraphId ?? null;
    expect(at(10)).toBe(heading!);
    const release = keepOutOfHostText({ ...editor, surface } as never, (id) => id === heading);
    expect(at(10)).toBe(goal!);
    expect(at(40)).toBe(goal!);
    release();
    keepOutOfHostText({ ...editor, surface } as never, () => true);
    expect(at(10)).toBeNull();
  } finally {
    dispose();
  }
});
