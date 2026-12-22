// Accents, group characters, limits, function names, phantoms, and fractions without a rule:
// every expression that is read writes markup that reads back the same.

import { describe, expect, test } from 'bun:test';
import {
  OFFICE_MATH_NAMESPACE_URI,
  WML_NAMESPACE_URI,
  projectOmmlEquation,
  readOoxmlPart,
  type EquationExpression,
  type OoxmlNode,
} from '@docx-editor.dev/core/store';
import {
  equationExpressionToLinearMath,
  equationExpressionToOmml,
} from '../package/omml-equation.ts';

function read(math: string): { expression: EquationExpression; text: string } {
  const part = readOoxmlPart(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" xmlns:m="${OFFICE_MATH_NAMESPACE_URI}"><w:body>` +
      `<w:p><m:oMath>${math}</m:oMath></w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!part.ok) throw new Error(part.reason);
  const find = (node: OoxmlNode): OoxmlNode | null => {
    if (node.kind === 'textValue') return null;
    if (node.localName === 'oMath') return node;
    for (const child of node.children) {
      const found = find(child);
      if (found) return found;
    }
    return null;
  };
  const projection = projectOmmlEquation(find(part.part.root)!)!;
  return { expression: projection.expression, text: projection.fallbackText };
}
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const x: EquationExpression = { kind: 'text', value: 'x' };
const n: EquationExpression = { kind: 'text', value: 'n' };

const CASES: readonly (readonly [name: string, markup: string, expression: EquationExpression])[] =
  [
    [
      'default accent',
      `<m:acc><m:e>${run('x')}</m:e></m:acc>`,
      { kind: 'accent', body: x, character: '\u0302' },
    ],
    [
      'arrow accent',
      `<m:acc><m:accPr><m:chr m:val="\u20d7"/></m:accPr><m:e>${run('x')}</m:e></m:acc>`,
      { kind: 'accent', body: x, character: '\u20d7' },
    ],
    [
      'default group character',
      `<m:groupChr><m:e>${run('x')}</m:e></m:groupChr>`,
      {
        kind: 'groupCharacter',
        body: x,
        character: '⏟',
        position: 'bottom',
        verticalJustification: 'top',
      },
    ],
    [
      'arrow under text',
      `<m:groupChr><m:groupChrPr><m:chr m:val="→"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>${run('x')}</m:e></m:groupChr>`,
      {
        kind: 'groupCharacter',
        body: x,
        character: '→',
        position: 'bottom',
        verticalJustification: 'bottom',
      },
    ],
    [
      'lower limit',
      `<m:limLow><m:e>${run('x')}</m:e><m:lim>${run('n')}</m:lim></m:limLow>`,
      { kind: 'limit', base: x, limit: n, position: 'below' },
    ],
    [
      'upper limit',
      `<m:limUpp><m:limUppPr/><m:e>${run('x')}</m:e><m:lim>${run('n')}</m:lim></m:limUpp>`,
      { kind: 'limit', base: x, limit: n, position: 'above' },
    ],
    [
      'function',
      `<m:func><m:fName>${run('n')}</m:fName><m:e>${run('x')}</m:e></m:func>`,
      { kind: 'function', name: n, body: x },
    ],
    [
      'phantom',
      `<m:phant><m:phantPr><m:show m:val="0"/><m:zeroWid/><m:transp m:val="on"/></m:phantPr><m:e>${run('x')}</m:e></m:phant>`,
      {
        kind: 'phantom',
        body: x,
        show: false,
        zeroWidth: true,
        zeroAscent: false,
        zeroDescent: false,
        transparent: true,
      },
    ],
    [
      'fraction without a rule',
      `<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${run('n')}</m:num><m:den>${run('x')}</m:den></m:f>`,
      { kind: 'fraction', numerator: n, denominator: x, noBar: true },
    ],
  ];

describe('attached structures', () => {
  test.each(CASES)('%s reads, writes, and reads back', (_name, markup, expression) => {
    expect(read(markup).expression).toEqual(expression);
    let id = 0;
    const written = equationExpressionToOmml(expression, () => `t${++id}`);
    expect(projectOmmlEquation(written)?.expression).toEqual(expression);
    // Compact text has no spelling for them, so it never writes one of them away.
    expect(equationExpressionToLinearMath(expression)).toBe('');
  });

  test('a drawn mark is part of the plain text of the equation', () => {
    expect(read(CASES[0]![1]).text).toBe('x\u0302');
  });

  test.each([
    ['an unknown property', '<m:acc><m:accPr><m:pos m:val="top"/></m:accPr><m:e/></m:acc>'],
    ['a mark that is not drawn', '<m:acc><m:accPr><m:chr m:val="\u0327"/></m:accPr><m:e/></m:acc>'],
    ['a skewed fraction', '<m:f><m:fPr><m:type m:val="skw"/></m:fPr><m:num/><m:den/></m:f>'],
    ['a limit without its text', '<m:limLow><m:e/></m:limLow>'],
  ])('%s keeps the text fallback', (_name, markup) => {
    expect(read(markup).expression.kind).toBe('fallback');
  });
});
