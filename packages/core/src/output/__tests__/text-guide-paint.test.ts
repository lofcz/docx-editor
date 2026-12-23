import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { createFixedMeasurer, layoutSemanticDocument } from '@docx-editor.dev/core/layout';
import { caretAt } from '../../layout/semantic-interaction.ts';
import { paintSemanticLayout } from '../semantic-paint.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;

test('a guide stands above its text on screen, out of the way of the caret and a selection', () => {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body><w:p>${run('ab')}<w:r><w:ruby><w:rubyPr><w:hpsRaise w:val="20"/></w:rubyPr><w:rt>${run('uvwxyz')}</w:rt><w:rubyBase>${run('CD')}</w:rubyBase></w:ruby></w:r>${run('ef')}</w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const layout = layoutSemanticDocument(read.part, 1, { measurer });
  const [block] = layout.pages[0]!.fragments;
  if (block?.kind !== 'paragraph') throw new Error('paragraph expected');
  const line = block.lines[0]!;
  const base = line.spans.find(({ guided }) => guided)!;
  const { risePt, parts } = base.guided!.guide;
  const container = document.createElement('div');
  paintSemanticLayout(container, layout, { scale: 2 });

  const guide = container.querySelector<HTMLElement>('.docx-text-guide')!;
  expect(guide.textContent).toBe('uvwxyz');
  expect(guide.getAttribute('contenteditable')).toBe('false');
  expect(guide.querySelector('[data-start]')).toBeNull();
  const small = guide.firstElementChild as HTMLElement;
  expect(parseFloat(small.style.left)).toBeCloseTo(parts[0]!.x * 2, 6);
  expect(parseFloat(small.style.top)).toBeCloseTo(-(risePt + parts[0]!.ascent) * 2, 6);

  // The text under the guide follows it at once, behind the room that the wide guide takes.
  const text = guide.nextElementSibling as HTMLElement;
  expect(text.dataset.start).toBe('2');
  const before = line.spans[line.spans.indexOf(base) - 1]!;
  const room = base.box.x - before.box.x - before.box.width;
  expect(room).toBeGreaterThan(0);
  expect(parseFloat(guide.style.marginLeft)).toBeCloseTo(room * 2, 6);
  const shown = [...container.querySelectorAll<HTMLElement>('.docx-line [data-start]')];
  expect(shown.map((span) => span.textContent).join('')).toBe('abCDef');
  const { paragraphId } = line.range;
  expect(caretAt(layout, { paragraphId, offset: 3 }, measurer)!.x).toBeGreaterThan(base.box.x);
});
