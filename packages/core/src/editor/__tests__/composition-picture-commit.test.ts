// Text composed beside an inline picture is committed once, and paint keeps no copy of it.
//
// An input method writes a bare text node, or a copied span, into the painted line. Paint keeps
// the line element and its runs across the commit, so it must drop what it did not paint: the
// next composition reads the line back and would commit that text again.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { createDocxEditor } from '../docx-editor.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const PICTURE =
  '<w:r><w:drawing ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<wp:inline><wp:extent cx="1270000" cy="127000"/><wp:docPr id="1" name="p1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:ext cx="1270000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/>' +
  '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

const open: (() => void)[] = [];
afterEach(() => {
  for (const close of open.splice(0)) close();
});

function mount(content: string) {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: zipSync({
      '[Content_Types].xml': strToU8(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`
      ),
      '_rels/.rels': strToU8(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}"><w:body><w:p>${content}</w:p><w:sectPr/></w:body></w:document>`
      ),
    }),
  });
  open.push(() => {
    editor.destroy();
    container.remove();
  });
  const surface = editor.surface!;
  const pages = container.querySelector<HTMLElement>('.docx-pages')!;
  const place = (offset: number) => {
    const position = { paragraphId: surface.session.paragraphIds()[0]!, offset };
    surface.setSelection({ anchor: position, head: position });
    pages.focus();
  };
  /** Compose `text` at the caret; `put` writes it where the browser would. */
  const compose = (offset: number, text: string, put: (text: string) => Text) => {
    place(offset);
    pages.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    const node = put(text);
    document.getSelection()!.setBaseAndExtent(node, node.length, node, node.length);
    pages.dispatchEvent(
      new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText' })
    );
    pages.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: text }));
    surface.flushPendingInput();
    surface.layout();
  };
  const line = () => container.querySelector<HTMLElement>('.layout-line')!;
  /** The nodes of the line that no paint makes. */
  const stray = () => [...line().childNodes].filter((node) => node.nodeType === Node.TEXT_NODE);
  return { surface, compose, line, stray, text: () => surface.session.bodyText() };
}

const spacerOf = (line: HTMLElement) => line.querySelector('.docx-inline-drawing-advance')!;

test('text composed after a picture is committed once across two compositions', () => {
  const view = mount(`<w:r><w:t>가나</w:t></w:r>${PICTURE}`);
  const picture = view.text().slice(2);
  expect(picture).toHaveLength(1);
  const afterPicture = (text: string) => {
    const node = document.createTextNode(text);
    spacerOf(view.line()).after(node);
    return node;
  };
  view.compose(3, '안녕', afterPicture);
  expect(view.text()).toBe(`가나${picture}안녕`);
  expect(view.stray()).toEqual([]);
  view.compose(3, '요', afterPicture);
  expect(view.text()).toBe(`가나${picture}요안녕`);
  expect(view.stray()).toEqual([]);
});

test('text composed in a copied span beside a picture is committed once', () => {
  const view = mount(`<w:r><w:t>가나</w:t></w:r>${PICTURE}`);
  const picture = view.text().slice(2);
  const inCopy = (text: string) => {
    const copy = document.createElement('span');
    const node = document.createTextNode(text);
    copy.append(node);
    spacerOf(view.line()).after(copy);
    return node;
  };
  view.compose(3, '안', inCopy);
  view.compose(3, '녕', inCopy);
  expect(view.text()).toBe(`가나${picture}녕안`);
  expect([...view.line().querySelectorAll('span')].every((node) => node.className)).toBe(true);
});

test('text composed inside a line of plain words is committed once', () => {
  const view = mount('<w:r><w:t>one two three</w:t></w:r>');
  const inRun = (text: string) => {
    const node = view.line().querySelector('.layout-run-text')!.firstChild as Text;
    node.insertData(3, text);
    return node;
  };
  view.compose(3, 'ab', inRun);
  view.compose(3, 'cd', inRun);
  expect(view.text()).toBe('onecdab two three');
  expect(view.line().textContent).toContain('onecdab two three');
  expect(view.stray()).toEqual([]);
});
