// The height of a line with an equation, with the packaged math face and real glyph ink.
import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  OFFICE_MATH_NAMESPACE_URI,
  WML_NAMESPACE_URI,
  projectOmmlEquation,
  readOoxmlPart,
  type OoxmlGenericElementNode,
} from '@docx-editor.dev/core/store';
import {
  DEFAULT_RUN_STYLE,
  FontResolutionError,
  HARFBUZZ_SHAPING_LIBRARY,
  createFixedMeasurer,
  createFontResourceSnapshot,
  createHarfBuzzTextShaper,
  createShapedMeasurer,
  harfBuzzFontValidator,
  initializeHarfBuzz,
  sha256FontBytes,
} from '../index.ts';
import { layoutEquation } from '../equation-layout.ts';

await initializeHarfBuzz();

const FACE = new URL('../../../../fonts/assets/LatinModernMath-Regular.otf', import.meta.url);
const bytes = new Uint8Array(readFileSync(FACE));
const face = { family: 'Latin Modern Math', weight: 400, style: 'normal' } as const;
const authored = { ...face, family: 'Cambria Math' };
const snapshot = createFontResourceSnapshot({
  epoch: 1,
  maxFontBytes: 2_000_000,
  resources: [{ request: face, id: 'math', bytes, hash: sha256FontBytes(bytes), faceIndex: 0 }],
  substitutions: [{ from: authored, to: face, match: 'coverage' }],
  validateFont: harfBuzzFontValidator,
});
const font = snapshot.resolve(authored);
if (font instanceof FontResolutionError) throw font;
const measurer = createShapedMeasurer({
  shaper: createHarfBuzzTextShaper(),
  resolveFont: () => font,
  fallback: createFixedMeasurer(6, 14),
  shapingLibrary: HARFBUZZ_SHAPING_LIBRARY,
  unicodeDataVersion: '15.1',
});

const SIZE = 12;
/** The line box of Cambria at 12 pt, ascent 1946 and descent 455 of 2048. */
const ASCENT = (SIZE * 1946) / 2048;
const DESCENT = (SIZE * 455) / 2048;
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;

function extentOf(body: string) {
  const read = readOoxmlPart(
    `<m:oMath xmlns:w="${WML_NAMESPACE_URI}" xmlns:m="${OFFICE_MATH_NAMESPACE_URI}">${body}</m:oMath>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const equation = projectOmmlEquation(read.part.root as OoxmlGenericElementNode)!;
  const { geometry } = layoutEquation(equation, measurer, {
    ...DEFAULT_RUN_STYLE,
    fontSizePt: SIZE,
  });
  return { ascent: geometry.baseline, descent: geometry.box.height - geometry.baseline };
}

const script = (kind: 'sup' | 'sub', text: string) => {
  const name = kind === 'sup' ? 'sSup' : 'sSub';
  return `<m:${name}><m:e>${run('x')}</m:e><m:${kind}>${run(text)}</m:${kind}></m:${name}>`;
};

test.each([
  ['a letter', run('n')],
  ['a sum with digits', run('n = 3')],
  ['a square', script('sup', '2')],
  ['an index', script('sub', '1')],
])('%s takes no more height than a line of Cambria', (_name, body) => {
  const { ascent, descent } = extentOf(body);
  expect(ascent).toBeCloseTo(ASCENT, 6);
  expect(descent).toBeCloseTo(DESCENT, 6);
});

test('a fraction raises its line by what it draws', () => {
  const { ascent, descent } = extentOf(
    `<m:f><m:num>${run('1')}</m:num><m:den>${run('4')}</m:den></m:f>`
  );
  expect(ascent).toBeGreaterThan(ASCENT + 2);
  expect(descent).toBeGreaterThan(DESCENT + 2);
  expect(ascent + descent).toBeLessThan(2 * (ASCENT + DESCENT) + 2);
});
