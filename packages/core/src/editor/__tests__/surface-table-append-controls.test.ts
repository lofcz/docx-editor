import { afterEach, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  resetTableCommandPlannerCallCount,
  tableCommandPlannerCallCount,
} from '../table-command-plan.ts';
import { createDocxEditor } from '../docx-editor.ts';
import { docx, paragraph as p } from './paginated-surface-fixtures.ts';
import { paragraphTextFromLayout } from '../../layout/semantic-interaction.ts';

const grid = '<w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>';
const cell = (text: string) => `<w:tc>${p(text)}</w:tc>`;
const table = `<w:tbl>${grid}<w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('C')}${cell('D')}</w:tr></w:tbl>`;
const cleanups: (() => void)[] = [];
afterEach(() => {
  cleanups.splice(0).forEach((cleanup) => cleanup());
});
async function mount(owned = false, markup = table, author?: string) {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    author,
    document: docx(p('Before') + markup + p('After')),
    tableControlRefusal: owned ? () => 'Owned table' : undefined,
  });
  cleanups.push(() => {
    editor.destroy();
    container.remove();
  });
  const surface = editor.surface!;
  const id = surface.session
    .paragraphIds()
    .find((id) => paragraphTextFromLayout(surface.layout(), id) === 'A')!;
  surface.setSelection({
    anchor: { paragraphId: id, offset: 0 },
    head: { paragraphId: id, offset: 0 },
  });
  await Promise.resolve();
  const control = (kind: string) =>
    container.querySelector<HTMLButtonElement>(`[data-table-append="${kind}"]`)!;
  const shape = () => {
    const table = surface.layout().pages[0]!.fragments.find((item) => item.kind === 'table');
    if (table?.kind !== 'table') throw Error('Missing table');
    return [table.rows.length, table.rows[0]!.cells.length];
  };
  return { editor, surface, control, shape, container };
}

test('the layer of the buttons holds no room in the scroll area', async () => {
  const { control, container } = await mount();
  expect(control('row')).not.toBeNull();
  const layer = container.querySelector<HTMLElement>('.docx-table-append-controls')!;
  expect([layer.style.width, layer.style.height]).toEqual(['', '']);
});

test('the corner appends a row and column in one undo transaction', async () => {
  const { editor, control, shape } = await mount();
  control('both').click();
  expect(shape()).toEqual([3, 3]);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(shape()).toEqual([2, 2]);
  expect(editor.exec({ type: 'redo' }).ok).toBe(true);
  expect(shape()).toEqual([3, 3]);
});
test('append buttons retain keyboard focus across repeated operations', async () => {
  const { control, shape } = await mount();
  const button = control('row');
  button.focus();
  button.click();
  await Promise.resolve();
  button.click();
  await Promise.resolve();
  expect(shape()).toEqual([4, 2]);
  expect(document.activeElement).toBe(button);
  control('column').click();
  expect(shape()).toEqual([4, 3]);
});
test('owned tables and viewing mode hide append buttons', async () => {
  expect((await mount(true)).control('row')).toBeNull();
  const { editor, control } = await mount();
  editor.setEditingMode('viewing');
  expect(control('row')).toBeNull();
});

test('append controls support authored tables without a column grid', async () => {
  const { editor, control, shape } = await mount(false, table.replace(grid, ''));
  expect(control('both').disabled).toBe(false);
  control('both').click();
  expect(shape()).toEqual([3, 3]);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(shape()).toEqual([2, 2]);
});

test('edge appends preserve locked cell content and obey enclosing control locks', async () => {
  const math =
    '<w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>2+2</w:t></w:r></w:sdtContent></w:sdt>';
  const worksheet = table.replace(p('D'), `<w:p>${math}</w:p>`);
  const { editor, control, shape } = await mount(false, worksheet);
  expect(control('both').disabled).toBe(false);
  control('both').click();
  expect(shape()).toEqual([3, 3]);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(shape()).toEqual([2, 2]);
  expect(editor.exec({ type: 'redo' }).ok).toBe(true);
  const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/document.xml']!);
  expect(xml.match(/2\+2/g)).toHaveLength(1);
  expect(xml).toContain('sdtContentLocked');
  const enclosed = `<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${worksheet}</w:sdtContent></w:sdt>`;
  expect((await mount(false, enclosed)).control('both').disabled).toBe(true);
});

test('append buttons follow the bottom and right edges and refresh visible labels', async () => {
  const { surface, control } = await mount();
  const row = control('row');
  const column = control('column');
  const corner = control('both');
  // Row spans the bottom edge, column spans the right edge, corner sits at their intersection.
  expect(row.style.height).toBe('16px');
  expect(parseFloat(row.style.width)).toBeGreaterThanOrEqual(16);
  expect(column.style.width).toBe('16px');
  expect(parseFloat(column.style.height)).toBeGreaterThanOrEqual(16);
  expect(corner.style.width).toBe('16px');
  expect(corner.style.height).toBe('16px');
  expect(parseFloat(row.style.left) + parseFloat(row.style.width)).toBeLessThan(
    parseFloat(corner.style.left)
  );
  expect(row.style.top).toBe(corner.style.top);
  expect(column.style.left).toBe(corner.style.left);
  expect(parseFloat(column.style.top) + parseFloat(column.style.height)).toBeLessThan(
    parseFloat(corner.style.top)
  );
  surface.setTableInteractionLabel((key) => `localized:${key}`);
  expect(row.title).toBe('localized:table.insertRowBelow');
  expect(row.getAttribute('aria-label')).toBe(row.title);
});

test('append controls create tracked row and column changes while suggesting', async () => {
  const { editor, control, shape } = await mount(false, table, 'Writer');
  editor.surface!.setEditingMode('suggest');
  await Promise.resolve();
  expect(control('both').disabled).toBe(false);
  control('both').click();
  expect(shape()).toEqual([3, 3]);
  const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/document.xml']!);
  expect(xml).toContain('w:author="Writer"');
  expect(xml).toContain('w:ins');
  expect(xml).toContain('w:cellIns');
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(shape()).toEqual([2, 2]);
});

test('append controls refuse suggesting without an author before activation', async () => {
  const { editor, control, shape } = await mount();
  editor.surface!.setEditingMode('suggest');
  await Promise.resolve();
  expect(control('both').disabled).toBe(true);
  expect(control('both').title).toContain('author');
  control('both').click();
  expect(shape()).toEqual([2, 2]);
});

test('append permission probes share row and column plans after a document command', async () => {
  const { editor, surface, control } = await mount();
  resetTableCommandPlannerCallCount();
  expect(editor.exec({ type: 'insertRow', where: 'below' }).ok).toBe(true);
  expect(tableCommandPlannerCallCount()).toBe(1);
  await Promise.resolve();
  expect(tableCommandPlannerCallCount()).toBe(3);
  resetTableCommandPlannerCallCount();
  const paragraphId = surface.session
    .paragraphIds()
    .find((id) => paragraphTextFromLayout(surface.layout(), id) === 'A')!;
  const position = { paragraphId, offset: 1 };
  surface.setSelection({ anchor: position, head: position });
  await Promise.resolve();
  expect(tableCommandPlannerCallCount()).toBe(0);
  control('both').click();
  expect(tableCommandPlannerCallCount()).toBe(2);
});

test('append controls stay hidden until their matching outer edge is hovered', async () => {
  const { control, container } = await mount();
  const pages = container.querySelector<HTMLElement>('.docx-pages')!;
  Object.defineProperty(pages, 'getBoundingClientRect', {
    configurable: true,
    value: () => ({
      left: 0,
      top: 0,
      right: 1000,
      bottom: 1000,
      width: 1000,
      height: 1000,
      x: 0,
      y: 0,
    }),
  });
  const row = control('row');
  const column = control('column');
  const corner = control('both');

  // With only the caret inside the table, none of the three append controls are edge-hovered.
  expect(row.dataset.edgeHover).toBe('false');
  expect(column.dataset.edgeHover).toBe('false');
  expect(corner.dataset.edgeHover).toBe('false');

  const tableLeft = parseFloat(row.style.left);
  const tableTop = parseFloat(column.style.top);
  const tableWidth = parseFloat(row.style.width);
  const tableHeight = parseFloat(column.style.height);
  const move = (localX: number, localY: number) =>
    pages.dispatchEvent(
      new PointerEvent('pointermove', {
        bubbles: true,
        clientX: tableLeft + localX,
        clientY: tableTop + localY,
      })
    );

  // Top-left inner cell: none visible.
  move(10, 5);
  expect([row.dataset.edgeHover, column.dataset.edgeHover, corner.dataset.edgeHover]).toEqual([
    'false',
    'false',
    'false',
  ]);

  // Bottom-left cell (last row, not last column): only row append bar.
  move(10, tableHeight - 3);
  expect([row.dataset.edgeHover, column.dataset.edgeHover, corner.dataset.edgeHover]).toEqual([
    'true',
    'false',
    'false',
  ]);

  // Top-right cell (last column, not last row): only column append bar.
  move(tableWidth - 3, 5);
  expect([row.dataset.edgeHover, column.dataset.edgeHover, corner.dataset.edgeHover]).toEqual([
    'false',
    'true',
    'false',
  ]);

  // Bottom-right corner: only corner append button.
  move(tableWidth - 2, tableHeight - 2);
  expect([row.dataset.edgeHover, column.dataset.edgeHover, corner.dataset.edgeHover]).toEqual([
    'false',
    'false',
    'true',
  ]);
});
