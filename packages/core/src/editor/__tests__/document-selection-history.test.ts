import { afterEach, expect, test } from 'bun:test';
import { caretAt } from '../../layout/semantic-interaction.ts';
import { mount, paragraph } from './paginated-surface-fixtures.ts';

const opened: ReturnType<typeof mount>[] = [];
afterEach(() => {
  for (const { surface, container } of opened.splice(0)) {
    surface.destroy();
    container.remove();
  }
});

test('undo and redo retain the verified page records for the document they restore', () => {
  const host = mount(paragraph('Start') + paragraph('A following paragraph.').repeat(90));
  opened.push(host);
  const { surface } = host;
  const first = surface.layout();
  surface.pasteRich('More text. '.repeat(200), null);
  const pasted = surface.layout();
  expect(pasted.pages[0] === first.pages[0]).toBe(false);
  surface.undo();
  expect(surface.session.bodyText().startsWith('Start')).toBe(true);
  expect(surface.layout().pages[0] === first.pages[0]).toBe(true);
  surface.redo();
  expect(surface.session.bodyText()).toContain('More text.');
  expect(surface.layout().pages[0] === pasted.pages[0]).toBe(true);
});

test('undo keeps the current block reservation when the document returns to its earlier text', () => {
  const host = mount(paragraph('First') + paragraph('Second'));
  opened.push(host);
  const { surface } = host;
  const [first, second] = surface.session.paragraphIds();
  const y = () => caretAt(surface.layout(), { paragraphId: second!, offset: 0 })!.y;
  const originalY = y();
  expect(surface.pasteRich('Several words. '.repeat(40), null)).toBe(true);
  surface.setBlockReservations(new Map([[first!, 35]]));
  surface.undo();
  expect(surface.session.bodyText()).toBe('First\nSecond');
  expect(y()).toBe(originalY + 35);
});

test('replacement undo restores the full selection across paragraphs', () => {
  const host = mount(paragraph('First') + paragraph('Second'));
  opened.push(host);
  const { surface } = host;
  surface.selectAll();
  const before = surface.state().selection;
  surface.type('Replacement');
  surface.undo();
  expect(surface.session.bodyText()).toBe('First\nSecond');
  expect(surface.state().selection).toEqual(before);
  surface.type('Q');
  expect(surface.session.bodyText()).toBe('Q');
});

test('replacement undo preserves a backward selection and redo restores the final caret', () => {
  const host = mount(paragraph('First') + paragraph('Second'));
  opened.push(host);
  const { surface } = host;
  const ids = surface.session.paragraphIds();
  const before = {
    anchor: { paragraphId: ids[1]!, offset: 4 },
    head: { paragraphId: ids[0]!, offset: 2 },
  };
  surface.setSelection(before);
  surface.type('XYZ');
  const after = surface.state().selection;
  expect(surface.session.bodyText()).toBe('FiXYZnd');
  const painted: (typeof after)[] = [];
  const stop = surface.observePaint({ afterPaint: () => painted.push(surface.state().selection) });
  painted.length = 0;
  surface.undo();
  expect(surface.state().selection).toEqual(before);
  expect(painted.length).toBeGreaterThan(0);
  for (const selection of painted) expect(selection).toEqual(before);
  painted.length = 0;
  surface.redo();
  expect(surface.state().selection).toEqual(after);
  expect(painted.length).toBeGreaterThan(0);
  for (const selection of painted) expect(selection).toEqual(after);
  stop();
  surface.type('Q');
  expect(surface.session.bodyText()).toBe('FiXYZQnd');
});

test('paste replacement undo restores a cross-paragraph selection', () => {
  const host = mount(paragraph('First') + paragraph('Second'));
  opened.push(host);
  const { surface, container } = host;
  surface.selectAll();
  const before = surface.state().selection;
  const clipboardData = new DataTransfer();
  clipboardData.setData('text/plain', 'Pasted');
  container
    .querySelector('.docx-pages')!
    .dispatchEvent(new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }));
  expect(surface.session.bodyText()).toBe('Pasted');
  surface.undo();
  expect(surface.state().selection).toEqual(before);
  expect(surface.session.bodyText()).toBe('First\nSecond');
});
