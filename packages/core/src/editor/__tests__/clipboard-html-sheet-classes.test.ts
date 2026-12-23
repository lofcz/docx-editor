import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { projectExternalHtml } from '../clipboard-html-read.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';

const RULES = [
  'table {mso-displayed-decimal-separator:"\\,"; mso-displayed-thousand-separator:" ";}',
  '@page {margin:.75in .7in .75in .7in; mso-header-margin:.3in;}',
  '.font5 {color:red; font-size:11.0pt; font-weight:700; font-family:Calibri, sans-serif;}',
  'td {padding-top:1px; color:black; font-size:11.0pt; font-weight:400; text-align:general; vertical-align:bottom; border:none; white-space:nowrap;}',
  '.xl65 {font-weight:700; background:yellow; mso-pattern:black none;}',
  '.xl66 {color:#C00000; font-style:italic; text-align:center; background:#DDEBF7; mso-pattern:black none;}',
  '.xl67 {border:.5pt solid windowtext;}',
];

/** The cells as Excel puts them on the clipboard. */
function sheet(cells: string, rules: readonly string[] = RULES): string {
  const projected = projectExternalHtml(
    '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta name=ProgId content=Excel.Sheet>' +
      `<style><!--${rules.join('\n')}--></style></head><body><table border=0 cellpadding=0 cellspacing=0 width=176 ` +
      `style='border-collapse:collapse;width:132pt'><!--StartFragment--><col width=88 span=2 style='width:66pt'>` +
      `<tr height=20 style='height:15.0pt'>${cells}</tr><!--EndFragment--></table></body></html>`
  );
  if (!projected.ok) throw new Error(projected.reason);
  const read = readOoxmlPackage(projected.fragmentBytes);
  if (!read.ok) throw new Error('not a package');
  return serializeOoxmlPart(read.package.parts.get(read.package.mainDocumentPart)!);
}
const cellsOf = (xml: string): string[] => xml.match(/<w:tc>.*?<\/w:tc>/gs) ?? [];

describe('cells copied from a spreadsheet', () => {
  test('keep the fill, the colour, the weight, the alignment and the lines of their classes', () => {
    const [head, name, lined] = cellsOf(
      sheet('<td class=xl65>Name</td><td class=xl66>Alena</td><td class=xl67>12</td>')
    );
    expect(head).toContain('w:fill="FFFF00"');
    expect(head).toContain('<w:b/>');
    expect(name).toContain('w:fill="DDEBF7"');
    expect(name).toContain('<w:color w:val="C00000"/>');
    expect(name).toContain('<w:i/>');
    expect(name).toContain('<w:jc w:val="center"/>');
    expect(name).not.toContain('<w:b/>');
    expect(lined!.match(/<w:(top|left|bottom|right) [^>]*w:val="single"/g)).toHaveLength(4);
  });

  test('take the defaults of the sheet from the document, not from the clipboard', () => {
    const [plain] = cellsOf(sheet('<td class=xl67>12</td>'));
    expect(plain).not.toContain('<w:sz ');
    expect(plain).not.toContain('<w:color ');
  });

  test('keep the format of a part of their text', () => {
    const [cell] = cellsOf(sheet('<td>one <font class="font5">two</font></td>'));
    const runs = cell!.match(/<w:r>.*?<\/w:r>/gs)!;
    expect(runs[0]).not.toContain('<w:b/>');
    expect(runs.at(-1)).toContain('<w:b/>');
    expect(runs.at(-1)).toContain('<w:color w:val="FF0000"/>');
  });

  test('let what a cell says itself win over its class', () => {
    const [cell] = cellsOf(sheet("<td class=xl65 style='background:#00FF00'>Name</td>"));
    expect(cell).toContain('w:fill="00FF00"');
    expect(cell).toContain('<w:b/>');
  });

  test('keep their text when the rules cannot be read', () => {
    const [cell] = cellsOf(sheet('<td class=xl65>Name</td>', [...RULES, '.xl68 {color:red']));
    expect(cell).toContain('Name');
    expect(cell).not.toContain('<w:b/>');
  });
});
