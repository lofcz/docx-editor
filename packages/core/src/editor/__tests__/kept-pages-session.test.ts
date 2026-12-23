// Typing keeps the pages without a layout pass, and what follows it costs no more than before.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { createFixedMeasurer } from '../../layout/fixed-measurer.ts';
import { mountPaginatedSurface, type PaginatedSurface } from '../paginated-surface.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

const PARAGRAPHS = 300;
const body = Array.from(
  { length: PARAGRAPHS },
  (_, at) =>
    `<w:p><w:r><w:t xml:space="preserve">Paragraph ${at} ${'with some more words '.repeat(at % 9)}</w:t></w:r></w:p>`
).join('');
const bytes = zipSync({
  '[Content_Types].xml': strToU8(
    `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
  ),
  '_rels/.rels': strToU8(
    `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
  ),
  'word/document.xml': strToU8(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`),
});

const open: PaginatedSurface[] = [];
afterEach(() => {
  for (const surface of open.splice(0)) surface.destroy();
  document.body.replaceChildren();
});

function mount(content: Uint8Array): PaginatedSurface {
  const container = document.createElement('div');
  document.body.append(container);
  const mounted = mountPaginatedSurface(container, content, { measurer: createFixedMeasurer() });
  if (!mounted.ok) throw new Error(mounted.reason);
  open.push(mounted.surface);
  return mounted.surface;
}

const placed = (surface: PaginatedSurface): number => surface.state().perf.placed;

function put(surface: PaginatedSurface, at: number, offset = 3): void {
  const point = { paragraphId: surface.session.paragraphIds()[at]!, offset };
  surface.setSelection({ anchor: point, head: point }, { flushPendingInput: true });
}

function type(surface: PaginatedSurface, text: string): void {
  for (const key of text) {
    surface.type(key);
    surface.layout();
  }
}

/** The pages equal those of the saved document. Ids of new paragraphs may differ in it. */
function check(surface: PaginatedSurface): void {
  const lines = (of: PaginatedSurface) =>
    of
      .layout()
      .pages.map((page) =>
        page.fragments.map((fragment) =>
          fragment.kind === 'paragraph'
            ? fragment.lines.map((line) => [line.box, line.spans.map(({ text }) => text).join('')])
            : null
        )
      );
  expect(lines(surface)).toEqual(lines(mount(surface.save())));
}

describe('a session behind pages that typing kept', () => {
  test('typing at two distant places and then Enter lays out neither what is between', () => {
    const surface = mount(bytes);
    put(surface, 2);
    const passes = surface.layout();
    type(surface, 'one');
    expect(placed(surface)).toBe(1);
    expect(surface.layout()).not.toBe(passes);

    put(surface, PARAGRAPHS - 10);
    type(surface, 'two');
    expect(placed(surface)).toBe(1);

    surface.splitParagraph();
    surface.layout();
    expect(placed(surface)).toBeLessThan(40);
    check(surface);

    put(surface, 4);
    surface.splitParagraph();
    surface.layout();
    expect(placed(surface)).toBeLessThan(80);
    check(surface);
  });

  test('undo and redo of keys and of Enter show the document of each step', () => {
    const surface = mount(bytes);
    const steps = 4;
    put(surface, 7);
    type(surface, 'abc');
    surface.splitParagraph();
    surface.layout();
    put(surface, 200);
    type(surface, 'def');
    surface.splitParagraph();
    surface.layout();
    check(surface);
    for (let step = 0; step < steps; step += 1) {
      surface.undo();
      surface.layout();
      check(surface);
    }
    for (let step = 0; step < steps; step += 1) {
      surface.redo();
      surface.layout();
      check(surface);
    }
  });
});
