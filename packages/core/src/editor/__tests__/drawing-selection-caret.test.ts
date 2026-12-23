// A selected picture or shape (`w:drawing`, CT_Drawing) shows its frame and no insertion point.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import {
  caretAtEndOf,
  decodePort,
  drawingDocument,
  selectFixtureDrawing,
} from './drawing-image-paste-fixture.ts';

const editors: DocxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

function mount(): { editor: DocxEditorInstance; container: HTMLElement } {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: drawingDocument(), imageDecodePort: decodePort });
  if (!editor.surface) throw new Error('surface failed to mount');
  editors.push(editor);
  return { editor, container };
}
const painted = (container: HTMLElement) =>
  container.querySelector('.docx-editor-one-surface__caret');
const nativeCaret = (container: HTMLElement) =>
  container.querySelector<HTMLElement>('.docx-pages')!.style.getPropertyValue('caret-color');

test('a selected drawing hides both carets, and a caret in the text shows again', () => {
  const { editor, container } = mount();
  caretAtEndOf(editor, 0);
  editor.focus();
  expect(painted(container)).not.toBeNull();
  for (const kind of ['picture', 'shape', 'textBox'] as const) {
    selectFixtureDrawing(editor, kind);
    expect(painted(container)).toBeNull();
    expect(nativeCaret(container)).toBe('transparent');
    caretAtEndOf(editor, 3);
    editor.focus();
    expect(painted(container)).not.toBeNull();
  }
});

test('the caret goes also when it already stands at the anchor of the picture', () => {
  const { editor, container } = mount();
  // The anchor of the picture is the end of its paragraph.
  selectFixtureDrawing(editor, 'picture');
  const at = editor.surface!.state().selection.head;
  caretAtEndOf(editor, 3);
  editor.surface!.setSelection({ anchor: at, head: at });
  editor.focus();
  selectFixtureDrawing(editor, 'picture');
  expect(painted(container)).toBeNull();
});
