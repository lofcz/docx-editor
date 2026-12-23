import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import { cellAddressAt } from '../../layout/semantic-cell-selection.ts';
import { paragraphTextOf } from '../../store/store/tree-op-apply.ts';
import { caret, mount, p, paragraphByText } from './table-command-plan-fixtures.ts';

const cell = (text: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${p(text)}</w:tc>`;
const table = (rows: readonly (readonly string[])[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="1200"/>'.repeat(3)}</w:tblGrid>` +
  `${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;
const PLAIN = table([1, 2, 3, 4].map((row) => ['A', 'B', 'C'].map((column) => cell(column + row))));

/** Runs a command with the caret in the cell of that text, then types a letter. */
function after(body: string, text: string, command: EditorCommand) {
  const editor = mount(body);
  const surface = editor.surface!;
  caret(surface, paragraphByText(text, surface));
  expect(editor.exec(command).ok).toBe(true);
  const { paragraphId } = surface.state().selection.head;
  const address = cellAddressAt((surface.flushPendingInput(), surface.layout()), paragraphId)!;
  const own = paragraphTextOf(surface.session.part(), paragraphId);
  surface.type('x');
  surface.flushPendingInput();
  return {
    editor,
    row: address.rowIndex,
    column: address.gridColumn,
    own,
    typed: paragraphTextOf(surface.session.part(), paragraphId),
  };
}

describe('the caret after a column came or went', () => {
  test('stands in the new column in its own row, and the next letter goes there', () => {
    for (const where of ['left', 'right'] as const) {
      const { row, column, own, typed } = after(PLAIN, 'B3', { type: 'insertColumn', where });
      expect({ row, column, own, typed }).toEqual({
        row: 2,
        column: where === 'left' ? 1 : 2,
        own: '',
        typed: 'x',
      });
    }
  });

  test('stands beside the deleted column in its own row', () => {
    expect(after(PLAIN, 'B3', { type: 'deleteColumn' }).own).toBe('C3');
    expect(after(PLAIN, 'C4', { type: 'deleteColumn' }).own).toBe('B4');
  });

  test('stands in the cell that shows where the column runs through a merge', () => {
    const body = table([
      [cell('A1'), cell('B1'), cell('C1')],
      [cell('A2'), cell('B2'), cell('Merged', '<w:vMerge w:val="restart"/>')],
      [cell('A3'), cell('B3'), cell('', '<w:vMerge/>')],
      [cell('Wide', '<w:gridSpan w:val="2"/>'), cell('C4')],
    ]);
    expect(after(body, 'B3', { type: 'deleteColumn' }).own).toBe('Merged');
    expect(after(body, 'C4', { type: 'insertColumn', where: 'left' })).toMatchObject({
      row: 3,
      own: '',
    });
  });

  test('comes back to its cell with one undo', () => {
    const { editor } = after(PLAIN, 'B3', { type: 'deleteColumn' });
    editor.exec({ type: 'undo' });
    editor.exec({ type: 'undo' });
    const { paragraphId } = editor.surface!.state().selection.head;
    expect(paragraphTextOf(editor.surface!.session.part(), paragraphId)).toBe('B3');
  });
});
