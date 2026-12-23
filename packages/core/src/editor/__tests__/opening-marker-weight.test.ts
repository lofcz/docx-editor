// A list marker's own weight and slant are part of the first font request.
//
// A lesson numbers its goals in a bold face that no text run uses. The first request asked for
// that family in its regular face only, so the bold face arrived after the first page and the
// whole document was laid out again.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type { FontFaceRequest } from '../../contracts/editor.ts';
import { initializeHarfBuzz, sha256FontBytes } from '../../layout/index.ts';
import { createDocxEditor } from '../docx-editor.ts';
import { docx } from './paginated-surface-fixtures.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A document with the one-level list 1, whose marker (`CT_Lvl`, §17.9.6) has `rPr`. */
function listed(body: string, rPr: string): Uint8Array {
  const files = unzipSync(docx(body));
  files['[Content_Types].xml'] = strToU8(
    strFromU8(files['[Content_Types].xml']!).replace(
      '</Types>',
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'
    )
  );
  files['word/_rels/document.xml.rels'] = strToU8(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdNum" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`
  );
  files['word/numbering.xml'] = strToU8(
    `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/><w:rPr>${rPr}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`
  );
  return zipSync(files);
}

const run = '<w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans"/></w:rPr><w:t>Goal</w:t></w:r>';
const item = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run}</w:p>`;
const plain = `<w:p>${run}</w:p>`;
const markerRun = '<w:rFonts w:ascii="Marker Face" w:hAnsi="Marker Face"/><w:b/><w:i/>';

/** Opens `document` with a resolver that has every face, and answers what each request asked. */
async function asked(document: Uint8Array): Promise<{ faces: string[][]; passes: number }> {
  await initializeHarfBuzz();
  const bytes = await Bun.file(
    new URL('../../layout/__tests__/fixtures/fonts/DejaVuSans.ttf', import.meta.url)
  ).bytes();
  const hash = sha256FontBytes(bytes);
  const faces: string[][] = [];
  const editor = createDocxEditor({
    container: globalThis.document.createElement('div'),
    document,
    fontPreparationWaitMs: 2000,
    fonts: (request) => {
      const wanted = request.faces ?? [];
      const id = (face: FontFaceRequest) => `${face.family} ${face.weight} ${face.style}`;
      faces.push(wanted.map(id));
      return Promise.resolve({
        sources: wanted.map((face) => ({ request: face, bytes, faceIndex: 0, hash, id: id(face) })),
      });
    },
  });
  try {
    const start = Date.now();
    while (!editor.surface) {
      if (Date.now() - start > 10_000) throw new Error('the document did not open');
      await new Promise((resolve) => setTimeout(resolve, 5));
    }
    await new Promise((resolve) => setTimeout(resolve, 60));
    return { faces, passes: editor.surface.state().perf.fullPasses };
  } finally {
    editor.destroy();
  }
}

test('the first request names the bold italic face that only a marker uses', async () => {
  const { faces, passes } = await asked(listed(plain + item, markerRun));
  expect(faces[0]).toContain('Marker Face 700 italic');
  expect(faces[0]).not.toContain('Marker Face 400 normal');
  // Nothing is asked for later, so the pages are laid out once.
  expect(faces.flat().filter((face) => face.startsWith('Marker Face'))).toHaveLength(1);
  expect(passes).toBe(1);
});

test('a list in the first blocks of a long document counts too', async () => {
  const { faces } = await asked(listed(plain + item + plain.repeat(200), markerRun));
  expect(faces[0]).toContain('Marker Face 700 italic');
  expect(faces.flat().filter((face) => face.startsWith('Marker Face'))).toHaveLength(1);
});

test('a level that no paragraph uses asks for no face', async () => {
  const { faces } = await asked(listed(plain, markerRun));
  expect(faces.flat().filter((face) => face.startsWith('Marker Face'))).toEqual([]);
});
