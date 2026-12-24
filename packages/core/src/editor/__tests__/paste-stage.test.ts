// A host completes what a paste lands inside the paste's own transaction, so the document never
// shows the content without that step, and one layout and one undo step hold both.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { contentControlPropertiesOf, contentControlsIn } from '../../store/index.ts';
import type { PasteStage } from '../../store/store/tree-package-fragment.ts';
import type { PaginatedSurface } from '../paginated-surface.ts';
import { mount, paragraph, putCaret } from './paginated-surface-fixtures.ts';

const CONTROL =
  '<w:sdt><w:sdtPr><w:id w:val="7"/><w:tag w:val="block:old"/></w:sdtPr><w:sdtContent>' +
  '<w:p><w:r><w:t>inside</w:t></w:r></w:p></w:sdtContent></w:sdt>';

const tags = (surface: PaginatedSurface): string[] =>
  contentControlsIn(surface.session.part().root).map(
    ({ node }) => contentControlPropertiesOf(node).tag ?? ''
  );
const xml = (surface: PaginatedSurface): string => serializeOoxmlPart(surface.session.part());

/** The document's first two paragraphs copied, the caret in its last one. */
function copied(): { surface: PaginatedSurface; text: string; html: string } {
  const { surface } = mount(paragraph('before') + CONTROL + paragraph('after') + paragraph('end'));
  const ids = surface.session.paragraphIds();
  surface.setSelection({
    anchor: { paragraphId: ids[0]!, offset: 0 },
    head: { paragraphId: ids[2]!, offset: 5 },
  });
  const { text, html } = surface.copyFlavours();
  putCaret(surface, 3, 3);
  return { surface, text, html: html! };
}

/** Give each control that the paste brought the tag `block:new`. */
const retag =
  (known: ReadonlySet<string>): PasteStage =>
  (ctx) => {
    const pkg = ctx.currentPackage();
    for (const { node } of contentControlsIn(pkg.parts.get(pkg.mainDocumentPart)!.root))
      if (!known.has(node.id))
        ctx.apply({ op: 'setContentControlProperties', controlId: node.id, tag: 'block:new' });
  };
const controlIds = (surface: PaginatedSurface): Set<string> =>
  new Set(contentControlsIn(surface.session.part().root).map(({ node }) => node.id));

describe('a paste that its host completes', () => {
  test('is one change, one undo step, and leaves the caret at its end', () => {
    const plain = copied();
    plain.surface.pasteRich(plain.text, plain.html);
    const caret = plain.surface.state().selection.head;

    const { surface, text, html } = copied();
    const before = xml(surface);
    const seen: string[][] = [];
    surface.session.subscribe(() => seen.push(tags(surface)));
    expect(surface.pasteRich(text, html, undefined, retag(controlIds(surface)))).toBe(true);

    // Nobody ever sees the copied tag on the new control.
    expect(seen).toEqual([['block:old', 'block:new']]);
    expect(surface.state().selection.head.offset).toBe(caret.offset);
    expect(surface.session.paragraphIds().indexOf(surface.state().selection.head.paragraphId)).toBe(
      plain.surface.session.paragraphIds().indexOf(caret.paragraphId)
    );
    const pasted = xml(surface);
    surface.undo();
    expect(xml(surface)).toBe(before);
    surface.redo();
    expect(xml(surface)).toBe(pasted);
    for (const each of [surface, plain.surface]) each.destroy();
  });

  test('lands on the next flavour when the step throws, and then throws its error', () => {
    const { surface, text, html } = copied();
    const before = xml(surface);
    expect(() =>
      surface.pasteRich(text, html, undefined, (ctx) => {
        retag(new Set())(ctx);
        throw new Error('no id');
      })
    ).toThrow('no id');
    // The text is there, and nothing of the refused fragment.
    expect(surface.session.bodyText().match(/inside/g)).toHaveLength(2);
    expect(tags(surface)).toEqual(['block:old']);
    surface.undo();
    expect(xml(surface)).toBe(before);
    surface.destroy();
  });

  test('completes a cut that comes back whole, too', () => {
    const { surface } = mount(paragraph('before') + CONTROL + paragraph('after'));
    const ids = surface.session.paragraphIds();
    surface.setSelection({
      anchor: { paragraphId: ids[0]!, offset: 0 },
      head: { paragraphId: ids[2]!, offset: 5 },
    });
    const { text, html } = surface.copyFlavours();
    surface.deleteSelection({ cut: true });
    const known = controlIds(surface);
    expect(surface.pasteRich(text, html, undefined, retag(known))).toBe(true);
    expect(tags(surface)).toEqual(['block:new']);
    surface.undo();
    expect(tags(surface)).toEqual([]);
    surface.destroy();
  });

  test('does not run for a paste that lands as plain text', () => {
    const { surface, text } = copied();
    let runs = 0;
    expect(surface.pasteRich(text, null, undefined, () => void (runs += 1))).toBe(true);
    expect(runs).toBe(0);
    surface.destroy();
  });
});
