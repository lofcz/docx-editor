// A paragraph pushed the blocks below it down the page. They move, and nothing inside them changes.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../../editor/paginated-surface.ts';
import { docx } from '../../editor/__tests__/paginated-surface-fixtures.ts';
import type { PreserveParagraphRoots } from '../semantic-paint-paragraph-roots.ts';
import { paintSemanticLayout, paintSemanticLayoutWithAuthorSlots } from '../semantic-paint.ts';

const p = (text: string, props = '') =>
  `<w:p><w:pPr>${props}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (inside: string) =>
  '<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>' +
  '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr/>${p('Vedle')}</w:tc><w:tc><w:tcPr/>${inside}${p('Pod')}</w:tc></w:tr></w:tbl>`;
/** Without the last digits, where a sum rounds anew at every place. */
const shown = (host: HTMLElement) =>
  host.innerHTML.replace(/\d+\.\d+/g, (number) => String(Number(Number(number).toFixed(4))));
const rules =
  '<w:pBdr><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/></w:pBdr>' +
  '<w:shd w:val="clear" w:fill="FFEEAA"/>';
const DML = 'http://schemas.openxmlformats.org/drawingml/2006';
/** A shape on a line of text. */
const shape = (id: number) =>
  `<w:p><w:r><w:t>Tvar </w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="${DML}/wordprocessingDrawing">` +
  `<wp:extent cx="762000" cy="381000"/><wp:docPr id="${id}" name="Tvar"/><a:graphic xmlns:a="${DML}/main">` +
  '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="381000"/></a:xfrm>' +
  '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>' +
  '</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

test('blocks below a split paragraph keep their elements and are not reported as changed', () => {
  const mounted = mountPaginatedSurface(
    document.createElement('div'),
    docx(
      p('První odstavec') +
        p('S pravítky', rules) +
        shape(1) +
        table(table(p('Uvnitř')) + shape(2)) +
        p('Poslední')
    ),
    { scale: 1.1 }
  );
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const at = { paragraphId: surface.session.paragraphIds()[0]!, offset: 5 };
  surface.setSelection({ anchor: at, head: at });
  const before = surface.layout();
  surface.splitParagraph();
  const split = surface.layout();
  surface.splitParagraph();
  const twice = surface.layout();
  surface.destroy();

  const host = document.createElement('div');
  const paint = (layout: typeof before) => {
    let changed: readonly string[] = [];
    paintSemanticLayoutWithAuthorSlots(
      host,
      layout,
      { scale: 1.1 },
      undefined,
      'attribute',
      (_kept, preserve: PreserveParagraphRoots) =>
        void preserve(
          0,
          (roots) => {
            changed = [...roots].map((root) => root.textContent!);
            return true;
          },
          (root) => root
        )
    );
    return changed;
  };
  paint(before);
  const below = [...host.querySelectorAll('.docx-paragraph-fragment, .docx-table-cell')].slice(1);
  expect(below.length).toBe(13);
  expect(host.querySelectorAll('.docx-drawing').length).toBe(2);
  // The second split finds the records that the first move left behind.
  for (const layout of [split, twice]) {
    for (const text of paint(layout)) expect('První odstavec').toContain(text.trim());
    const fresh = document.createElement('div');
    paintSemanticLayout(fresh, layout, { scale: 1.1 });
    expect(shown(host)).toBe(shown(fresh));
    expect(below.every((element) => host.contains(element))).toBe(true);
  }

  // The same without a host that borrows elements.
  const alone = document.createElement('div');
  paintSemanticLayout(alone, before, { scale: 1.1 });
  const kept = [...alone.querySelectorAll('.docx-paragraph-fragment, .docx-table-cell')].slice(1);
  for (const layout of [split, twice, split, before]) {
    paintSemanticLayout(alone, layout, { scale: 1.1 });
    const fresh = document.createElement('div');
    paintSemanticLayout(fresh, layout, { scale: 1.1 });
    expect(shown(alone)).toBe(shown(fresh));
    expect(kept.every((element) => alone.contains(element))).toBe(true);
  }
});
