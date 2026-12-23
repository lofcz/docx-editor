import { expect, test } from 'bun:test';
import { createFixedMeasurer, layoutSemanticDocument } from '../../layout/semantic-layout.ts';
import { mockReadyImageResource } from '../../store/__tests__/drawing-ready-fixture.ts';
import {
  DEFAULT_DRAWING_PROJECTION_LIMITS,
  projectDrawing,
} from '../../store/package/drawing-projection.ts';
import { readOoxmlPart, WML_NAMESPACE_URI } from '../../store/package/ooxml-tree.ts';
import { paintPrintSheets } from '../print-sheets.ts';

const OWNER = '/word/document.xml';
const PAGES = 9;

/** One picture on every page, as a letterhead has it. */
function layout() {
  const drawing = (index: number) =>
    '<w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
    `<wp:docPr id="${index + 1}" name="Logo ${index}"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch/></pic:blipFill><pic:spPr><a:xfrm>' +
    '<a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect">' +
    '<a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
  const body = Array.from(
    { length: PAGES },
    (_, index) =>
      `<w:p><w:pPr>${index ? '<w:pageBreakBefore/>' : ''}</w:pPr><w:r>${drawing(index)}</w:r><w:r><w:t>Page ${index}</w:t></w:r></w:p>`
  ).join('');
  const parsed = readOoxmlPart(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" ` +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<w:body>${body}</w:body></w:document>`,
    { name: OWNER, contentType: 'application/xml' }
  );
  if (!parsed.ok) throw new Error(parsed.reason);
  const resource = mockReadyImageResource({ bytes: new Uint8Array([1]), partName: '/logo.png' });
  return layoutSemanticDocument(parsed.part, 1, {
    measurer: createFixedMeasurer(6, 14),
    inlineDrawingLayout: {
      ownerPartName: OWNER,
      project: (node) =>
        projectDrawing(node, { ownerPartName: OWNER, limits: DEFAULT_DRAWING_PROJECTION_LIMITS }),
      resourceOf: () => resource,
    },
  });
}

test('a long document is built page by page, unseen, with one address per picture', async () => {
  const root = document.createElement('div');
  document.body.append(root);
  const created: string[] = [];
  const revoked: string[] = [];
  const shown: boolean[] = [];
  const sheets = await paintPrintSheets(root, layout(), {
    paint: {
      imageUrlPort: {
        create: () => {
          created.push(`blob:logo/${created.length}`);
          return created.at(-1)!;
        },
        revoke: (url) => revoked.push(url),
      },
    },
    pause: () => {
      shown.push(root.style.display !== 'none');
      return null;
    },
  });
  expect(sheets.pages).toHaveLength(PAGES);
  expect([...root.children].every((element, index) => element === sheets.pages[index])).toBe(true);
  expect(sheets.pages.map((page) => /Page \d/.exec(page.textContent!)?.[0])).toEqual(
    Array.from({ length: PAGES }, (_, index) => `Page ${index}`)
  );
  // The browser would lay the growing document out again at every pause.
  expect(shown.length).toBeGreaterThan(1);
  expect(shown).not.toContain(true);
  expect(root.hasAttribute('style')).toBe(false);

  const images = [...root.querySelectorAll('img')].map((image) => image.getAttribute('src'));
  expect(images).toHaveLength(PAGES);
  expect(new Set(images)).toEqual(new Set(['blob:logo/0']));
  expect(created).toHaveLength(1);
  expect(revoked).toEqual([]);
  sheets.dispose();
  expect(revoked).toEqual(created);
  root.remove();
});
