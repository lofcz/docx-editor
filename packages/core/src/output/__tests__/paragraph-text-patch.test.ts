// A key in plain text writes the changed runs of its paragraph, and the offsets after them.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../../editor/paginated-surface.ts';
import type { SemanticLayout } from '../../layout/semantic-records.ts';
import { docx } from '../../editor/__tests__/paginated-surface-fixtures.ts';
import { paintSemanticLayout } from '../semantic-paint.ts';

const run = (text: string, bold = false) =>
  `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const plain = 'Žluťoučký kůň úpěl ďábelské ódy a neslyšel ozvěnu. '.repeat(5);
const body =
  `<w:p>${run(plain)}</w:p>` +
  `<w:p>${run('Zadání: ', true)}${run(plain)}${run('konec', true)}${run(' – „uvozovky“.')}</w:p>` +
  `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run(plain)}</w:p>`;

function layouts(paragraph: number, offset: number): [SemanticLayout, SemanticLayout] {
  const mounted = mountPaginatedSurface(document.createElement('div'), docx(body), {
    scale: 1,
  });
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const paragraphId = surface.session.paragraphIds()[paragraph]!;
  const at = { paragraphId, offset };
  surface.setSelection({ anchor: at, head: at });
  const before = surface.layout();
  surface.type('i');
  const after = surface.layout();
  surface.destroy();
  return [before, after];
}

const lines = (host: HTMLElement) => [...host.querySelectorAll<HTMLElement>('.docx-line')];

for (const [name, paragraph, kept] of [
  ['one style', 0, true],
  ['several styles', 1, true],
  ['justified text', 2, false],
] as const)
  test(`a key in a paragraph with ${name} paints as from nothing`, () => {
    const [before, after] = layouts(paragraph, 12);
    const host = document.createElement('div');
    paintSemanticLayout(host, before, { scale: 1 });
    const old = lines(host);
    const runs = old.map((line) => [...line.children]);
    paintSemanticLayout(host, after, { scale: 1 });
    const fresh = document.createElement('div');
    paintSemanticLayout(fresh, after, { scale: 1 });
    expect(host.innerHTML).toBe(fresh.innerHTML);
    expect(lines(host)).toEqual(old);
    if (kept) expect(lines(host).map((line) => [...line.children])).toEqual(runs);
  });
