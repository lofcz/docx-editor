// A text box whose text is bent into a shape (`a:prstTxWarp`): the flat story and the glyphs over it.

import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { WML_NAMESPACE_URI as W } from '@docx-editor.dev/core/store';
import {
  FontResolutionError,
  HARFBUZZ_SHAPING_LIBRARY,
  createFixedMeasurer,
  createFontResourceSnapshot,
  createHarfBuzzTextShaper,
  createShapedMeasurer,
  harfBuzzFontValidator,
  initializeHarfBuzz,
  layoutSemanticDocument,
  sha256FontBytes,
  type FontRequest,
  type TextMeasurer,
} from '../index.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const [WIDTH, HEIGHT] = [240, 100];
let measurer: TextMeasurer;

beforeAll(async () => {
  await initializeHarfBuzz();
  const request: FontRequest = { family: 'DejaVu Sans', weight: 400, style: 'normal' };
  const bytes = new Uint8Array(
    readFileSync(new URL('./fixtures/fonts/DejaVuSans.ttf', import.meta.url))
  );
  const resolved = createFontResourceSnapshot({
    epoch: 1,
    maxFontBytes: 2_000_000,
    resources: [{ request, id: 'dejavu', bytes, hash: sha256FontBytes(bytes), faceIndex: 0 }],
    validateFont: harfBuzzFontValidator,
  }).resolve(request);
  if (resolved instanceof FontResolutionError) throw resolved;
  measurer = createShapedMeasurer({
    shaper: createHarfBuzzTextShaper(),
    resolveFont: () => resolved,
    fallback: createFixedMeasurer(6, 14),
    shapingLibrary: HARFBUZZ_SHAPING_LIBRARY,
    unicodeDataVersion: '15.1',
  });
});

const run = (text: string, color = '') =>
  `<w:r><w:rPr>${color && `<w:color w:val="${color}"/>`}<w:sz w:val="40"/></w:rPr><w:t>${text}</w:t></w:r>`;
const paragraph = (runs: string) => `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${runs}</w:p>`;

function storyOf(warp: string, content = paragraph(run('HI', 'FF0000') + run('IH'))) {
  const size = `cx="${WIDTH * 12_700}" cy="${HEIGHT * 12_700}"`;
  const drawing =
    `<w:drawing><wp:inline><wp:extent ${size}/><wp:docPr id="1" name="a"/><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/>` +
    `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
    `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0">${warp}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  const part = load(
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:body><w:p><w:r>${drawing}</w:r></w:p></w:body></w:document>`
  );
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    inlineDrawingLayout: layoutContext(part),
  });
  const [block] = layout.pages[0]!.fragments;
  if (block?.kind !== 'paragraph') throw new Error('No paragraph');
  return block.lines[0]!.drawings![0]!.textboxStory!;
}
const preset = (name: string, values = '') =>
  `<a:prstTxWarp prst="${name}"><a:avLst>${values}</a:avLst></a:prstTxWarp>`;
/** The box of each glyph in points, in the order of the text. */
const glyphs = (story: ReturnType<typeof storyOf>) =>
  story.warp!.flatMap(({ subpathsEmu }) =>
    subpathsEmu.map((points) => ({
      left: Math.min(...points.map(({ x }) => x)) / 12_700,
      right: Math.max(...points.map(({ x }) => x)) / 12_700,
      top: Math.min(...points.map(({ y }) => y)) / 12_700,
      bottom: Math.max(...points.map(({ y }) => y)) / 12_700,
    }))
  );

test('text fills its shape, in the colours of its runs, and stays in the box for editing', () => {
  const story = storyOf(preset('textTriangle'));
  expect(story.fragments).toHaveLength(1);
  expect(story.warp!.map(({ fillHex }) => fillHex)).toEqual(['FF0000', '000000']);
  const [first, second, third, last] = glyphs(story);
  expect(first!.left).toBeCloseTo(0, 0);
  expect(last!.right).toBeCloseTo(WIDTH, 0);
  expect(second!.bottom - second!.top).toBeGreaterThan(first!.bottom - first!.top);
  expect(third!.bottom).toBeCloseTo(HEIGHT, 0);
});

test('text on an arch has its own size, in the middle where the paragraph is centred', () => {
  const [first, second, , last] = glyphs(storyOf(preset('textArchUp')));
  expect(second!.bottom - second!.top).toBeCloseTo(20 * 0.73, 0);
  expect(first!.left + last!.right).toBeCloseTo(WIDTH, 0);
  expect(last!.right - first!.left).toBeLessThan(60);
});

test('an adjust value moves the shape', () => {
  const values = '<a:gd name="adj" fmla="val 20000"/>';
  const [low] = glyphs(storyOf(preset('textTriangle', values)));
  const [high] = glyphs(storyOf(preset('textTriangle')));
  expect(low!.top).toBeLessThan(high!.top - 10);
});

test('flat text and an empty box have nothing over them', () => {
  expect(storyOf('').warp).toBeUndefined();
  expect(storyOf(preset('textNoShape')).warp).toBeUndefined();
  expect(storyOf(preset('textWave1'), paragraph('')).warp).toBeUndefined();
});
