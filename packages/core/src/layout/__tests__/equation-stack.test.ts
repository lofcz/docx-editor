// Structures whose parts stand over each other: accents (`m:acc`), group characters
// (`m:groupChr`), limits (`m:limLow`, `m:limUpp`), fractions without a rule, and phantoms.

import { describe, expect, test } from 'bun:test';
import {
  OFFICE_MATH_NAMESPACE_URI,
  WML_NAMESPACE_URI,
  readOoxmlPart,
} from '@docx-editor.dev/core/store';
import { equationStrokeBox, type EquationStackGeometry } from '../equation-stack.ts';
import type { EquationGeometry } from '../equation-layout.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { layoutSemanticDocument } from '../semantic-layout.ts';
import { linesOf } from '../semantic-records.ts';

const measurer = createFixedMeasurer(6, 14);
const EM = 10;
const units = (value: number) => (value / 2048) * EM;

function geometryOf(math: string): EquationGeometry {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" xmlns:m="${OFFICE_MATH_NAMESPACE_URI}"><w:body>` +
      `<w:p><w:r><w:t>a </w:t></w:r><m:oMath>${math}</m:oMath></w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const span = linesOf(layoutSemanticDocument(read.part, 1, { measurer }))
    .flatMap((line) => line.spans)
    .find((candidate) => candidate.equation);
  if (!span?.equation) throw new Error('missing equation');
  return span.equation.geometry;
}
function stackOf(math: string): EquationStackGeometry {
  const geometry = geometryOf(math);
  if (geometry.kind !== 'stack') throw new Error(`no stack: ${geometry.kind}`);
  return geometry;
}
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const accent = (character: string, body: string) =>
  `<m:acc><m:accPr><m:chr m:val="${character}"/></m:accPr><m:e>${run(body)}</m:e></m:acc>`;
/** The height of a part's baseline above the baseline of the structure. */
const rise = (stack: EquationStackGeometry, index: number) =>
  stack.baseline - stack.items[index]!.box.y - stack.items[index]!.baseline;
const strokesOf = (stack: EquationStackGeometry) => {
  const boxes = stack.strokes.map(equationStrokeBox);
  return {
    left: Math.min(...boxes.map((box) => box.x)),
    right: Math.max(...boxes.map((box) => box.x + box.width)),
    top: Math.min(...boxes.map((box) => box.y)),
    bottom: Math.max(...boxes.map((box) => box.y + box.height)),
  };
};

describe('m:acc (22.1.2.1)', () => {
  test('an accent without properties is a circumflex, centred over the base and above it', () => {
    const stack = stackOf(`<m:acc><m:e>${run('ab')}</m:e></m:acc>`);
    expect(stack.items).toHaveLength(1);
    expect(stack.strokes).toHaveLength(2);
    const drawn = strokesOf(stack);
    expect((drawn.left + drawn.right) / 2).toBeCloseTo(stack.box.width / 2, 6);
    expect(drawn.bottom).toBeLessThan(stack.items[0]!.box.y + stack.items[0]!.baseline);
    // The accent changes neither the width nor the baseline of its base.
    expect(stack.box.width).toBe(stack.items[0]!.box.width);
    expect(rise(stack, 0)).toBeCloseTo(0, 6);
  });

  test('an arrow covers a wide base, and a dot keeps its size', () => {
    const wide = stackOf(accent('\u20d7', 'ABCDEF'));
    const drawn = strokesOf(wide);
    expect(drawn.right - drawn.left).toBeCloseTo(wide.box.width, 6);
    const dot = strokesOf(stackOf(accent('\u0307', 'ABCDEF')));
    expect(dot.right - dot.left).toBeCloseTo(units(236), 6);
  });

  test('a mark that layout does not draw keeps the text', () => {
    expect(geometryOf(accent('\u0338', 'a')).kind).toBe('fallback');
  });
});

describe('m:groupChr (22.1.2.41)', () => {
  const group = (properties: string, body = 'a+b+c+d') =>
    stackOf(
      `<m:groupChr><m:groupChrPr>${properties}</m:groupChrPr><m:e>${run(body)}</m:e></m:groupChr>`
    );
  test('a brace under the body leaves the body on the baseline', () => {
    const stack = group('');
    const drawn = strokesOf(stack);
    expect(rise(stack, 0)).toBeCloseTo(0, 6);
    expect(drawn.top).toBeGreaterThan(stack.baseline);
    expect(drawn.right - drawn.left).toBeCloseTo(stack.box.width, 6);
  });

  test('the position and the vertical justification give the four layouts of 22.1.2.119', () => {
    const at = (position: string, justification: string) => {
      const stack = group(
        `<m:chr m:val="→"/><m:pos m:val="${position}"/><m:vertJc m:val="${justification}"/>`,
        'n'
      );
      const drawn = strokesOf(stack);
      return { body: rise(stack, 0), mark: stack.baseline - (drawn.top + drawn.bottom) / 2 };
    };
    // The body on the baseline, the arrow over or under it.
    expect(at('top', 'bot').body).toBeCloseTo(0, 6);
    expect(at('top', 'bot').mark).toBeGreaterThan(units(976));
    expect(at('bot', 'top').body).toBeCloseTo(0, 6);
    expect(at('bot', 'top').mark).toBeLessThan(0);
    // The arrow on the math axis, the body over or under it.
    expect(at('bot', 'bot').mark).toBeCloseTo(units(585), 6);
    expect(at('bot', 'bot').body).toBeGreaterThan(units(976));
    expect(at('top', 'top').mark).toBeCloseTo(units(585), 6);
    expect(at('top', 'top').body).toBeLessThan(0);
  });
});

describe('m:limLow (22.1.2.54) and m:limUpp (22.1.2.56)', () => {
  const limit = (name: string) =>
    stackOf(`<m:${name}><m:e>${run('lim')}</m:e><m:lim>${run('n→∞')}</m:lim></m:${name}>`);
  test('the limit is reduced, centred, and below or above the base', () => {
    const low = limit('limLow');
    const upper = limit('limUpp');
    expect(rise(low, 0)).toBeCloseTo(0, 6);
    expect(rise(low, 1)).toBeLessThan(-units(1240));
    expect(rise(upper, 1)).toBeGreaterThan(units(500));
    const [base, script] = low.items as [EquationGeometry, EquationGeometry];
    expect(script.box.x + script.box.width / 2).toBeCloseTo(base.box.x + base.box.width / 2, 6);
    expect(script.kind === 'text' && script.fontSizePt).toBe(7);
  });

  test('a function name and its argument stand in one row with a thin space', () => {
    const row = geometryOf(
      `<m:func><m:fName><m:limLow><m:e>${run('lim')}</m:e><m:lim>${run('n')}</m:lim></m:limLow>` +
        `</m:fName><m:e>${run('x')}</m:e></m:func>`
    );
    if (row.kind !== 'row') throw new Error(row.kind);
    const [name, body] = row.items as [EquationGeometry, EquationGeometry];
    expect(name.kind).toBe('stack');
    expect(body.box.x - name.box.x - name.box.width).toBeCloseTo((3 / 18) * EM, 6);
  });
});

test('a fraction without a rule draws no rule and keeps a gap between its parts (22.1.2.118)', () => {
  const stack = stackOf(
    `<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${run('n')}</m:num><m:den>${run('k')}</m:den></m:f>`
  );
  expect(stack.strokes).toHaveLength(0);
  expect(rise(stack, 0)).toBeGreaterThanOrEqual(units(940) - 1e-9);
  expect(rise(stack, 1)).toBeLessThanOrEqual(-units(770) + 1e-9);
  const [upper, lower] = stack.items as [EquationGeometry, EquationGeometry];
  expect(lower.box.y).toBeGreaterThan(upper.box.y + upper.baseline);
});

describe('m:phant (22.1.2.81)', () => {
  const phantom = (properties: string) =>
    stackOf(`<m:phant><m:phantPr>${properties}</m:phantPr><m:e>${run('abc')}</m:e></m:phant>`);
  test('a hidden body keeps its space', () => {
    const shown = phantom('');
    const hidden = phantom('<m:show m:val="0"/>');
    expect(shown.hidden).toBeUndefined();
    expect(hidden.hidden).toBe(true);
    expect(hidden.box).toEqual(shown.box);
  });

  test('zero width, ascent, and descent take their part of the space away', () => {
    expect(phantom('<m:zeroWid/>').box.width).toBe(0);
    const root = (body: string) => {
      const geometry = geometryOf(
        `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${body}</m:e></m:rad>`
      );
      if (geometry.kind !== 'radical') throw new Error(geometry.kind);
      return geometry.baseline;
    };
    const flat = `<m:phant><m:phantPr><m:zeroAsc/></m:phantPr><m:e>${run('abc')}</m:e></m:phant>`;
    expect(root(flat)).toBeLessThan(root(run('abc')));
  });
});
