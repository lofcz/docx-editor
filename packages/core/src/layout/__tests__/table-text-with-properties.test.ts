// A letter in a cell and another property of its row or cell, in one step. That is how a letter
// comes along with the edit of another author. The kept page of the table takes the new text alone,
// so it must not go on with the old property.

import { expect, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { shown } from '../flow/__tests__/document-stories.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import { load } from './table-row-keep-fixtures.ts';

const measurer = createFixedMeasurer(6, 12);

const row = (text: string, properties = '', cell = ''): string =>
  `<w:tr><w:trPr>${properties}</w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${cell}</w:tcPr>` +
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;

const document = (first: string): OoxmlPart =>
  load(
    '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
      `<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${first}${row('Sub')}${row('Body')}</w:tbl><w:p/>`
  );

const plain = (part: OoxmlPart, revision: number, options = {}): unknown =>
  JSON.parse(
    JSON.stringify(shown(layoutSemanticDocument(part, revision, { measurer, ...options })))
  );

const HEIGHT = (value: number): string => `<w:trHeight w:val="${value}" w:hRule="exact"/>`;
const PROPERTIES: Readonly<Record<string, readonly [readonly string[], readonly string[]]>> = {
  'the header mark of the row': [['<w:tblHeader w:val="0"/>'], ['<w:tblHeader w:val="1"/>']],
  'the height of the row': [[HEIGHT(600)], [HEIGHT(900)]],
  'the shading of the cell': [
    ['', '<w:shd w:val="clear" w:fill="FFFFFF"/>'],
    ['', '<w:shd w:val="clear" w:fill="FF0000"/>'],
  ],
  'the vertical alignment in the cell': [
    [HEIGHT(900), '<w:vAlign w:val="top"/>'],
    [HEIGHT(900), '<w:vAlign w:val="bottom"/>'],
  ],
};

for (const [name, [before, after]] of Object.entries(PROPERTIES))
  test(`${name} changes along with a letter`, () => {
    const live = { session: createLayoutSession(), cache: createParagraphLayoutCache<never>() };
    const old = plain(document(row('Head', ...before)), 1, live);
    const next = document(row('Hxead', ...after));
    const fresh = plain(next, 2);
    expect(plain(next, 2, live)).toEqual(fresh);
    expect(fresh).not.toEqual(plain(document(row('Hxead', ...before)), 2));
    expect(plain(document(row('Head', ...before)), 3, live)).toEqual(old);
  });
