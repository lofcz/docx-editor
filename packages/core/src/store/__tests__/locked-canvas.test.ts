// A locked canvas (`lc:lockedCanvas`) shows its shapes, in its own coordinates, and their text.

import { expect, test } from 'bun:test';
import { projectDrawingsInPart } from '../package/drawing-projection.ts';
import { readOoxmlPart } from '../package/ooxml-tree.ts';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const LC = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';

test('a locked canvas shows its shapes and their text', () => {
  const box = (x: number, words: string) =>
    '<a:sp><a:nvSpPr><a:cNvPr id="2" name="Box"/><a:cNvSpPr/></a:nvSpPr><a:spPr><a:xfrm>' +
    `<a:off x="${x}" y="500"/><a:ext cx="1000" cy="1000"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:spPr>' +
    `<a:txSp><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></a:txBody><a:useSpRect/></a:txSp></a:sp>`;
  const read = readOoxmlPart(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      `xmlns:a="${A}" xmlns:lc="${LC}"><w:body><w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
      '<wp:extent cx="400000" cy="200000"/><wp:docPr id="1" name="Canvas"/>' +
      `<a:graphic><a:graphicData uri="${LC}"><lc:lockedCanvas><a:nvGrpSpPr><a:cNvPr id="0" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr>` +
      '<a:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400000" cy="200000"/><a:chOff x="1000" y="500"/><a:chExt cx="4000" cy="2000"/></a:xfrm></a:grpSpPr>' +
      `${box(1000, 'Label')}${box(4000, 'Second')}</lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const [canvas] = projectDrawingsInPart(read.part);
  expect(canvas!.diagnostics).toEqual([]);
  expect(canvas!.vectorShape!.components).toHaveLength(2);
  expect(canvas!.vectorShape!.components[0]!.fillHex).toBe('FF0000');
  expect(canvas!.groupTextboxes!.map(({ frameEmu }) => frameEmu)).toEqual([
    { x: 0, y: 0, cx: 100_000, cy: 100_000 },
    { x: 300_000, y: 0, cx: 100_000, cy: 100_000 },
  ]);
  // The same text on every reading, so that layout keeps its lines.
  const [again] = projectDrawingsInPart(read.part);
  expect(again!.groupTextboxes![0]!.story.content).toBe(canvas!.groupTextboxes![0]!.story.content);
});
