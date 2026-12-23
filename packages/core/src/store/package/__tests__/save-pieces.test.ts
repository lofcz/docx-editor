// The save keeps the compressed pieces of a part and compresses again only what an edit changed.
// These tests hold it to two rules: the bytes are those of a first save of the same document, and
// the work follows the edit, not the document.

import { describe, expect, test } from 'bun:test';
import { inflateSync } from 'fflate';
import { crc32Update, deflatePiece, entryOfPieces, joinedCrc } from '../deflate-pieces.ts';
import type { DeflatedEntry } from '../deflate-pieces.ts';
import { replaceNode, spliceChildren } from '../ooxml-edit.ts';
import { canonicalSerializeNodeVisits } from '../ooxml-serialize.ts';
import { deflateOoxmlPartSteps } from '../ooxml-serialize-steps.ts';
import {
  readOoxmlPart,
  serializeOoxmlPart,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '../ooxml-tree.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

function part(body: string): OoxmlPart {
  const xml = `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
  const read = readOoxmlPart(xml, { name: '/word/document.xml', contentType: 'application/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

function written(value: OoxmlPart): DeflatedEntry {
  const steps = deflateOoxmlPartSteps(value);
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

/** Nodes that no save has seen, and the same markup. */
const unseen = (value: OoxmlPart): OoxmlPart => ({ ...value, root: structuredClone(value.root) });
const bytesOf = (entry: DeflatedEntry) => Buffer.concat(entry.compressed);
const crcOf = (data: Uint8Array) => ~crc32Update(-1, data) >>> 0;
const bodyOf = (value: OoxmlPart) => value.root.children[0] as OoxmlElement;

const text = (next: ReturnType<typeof random>) =>
  Array.from({ length: 5 + next(60) }, () => (next(1e6) + 1e6).toString(36)).join(' ');
const paragraph = (content: string) => `<w:p><w:r><w:t>${content}</w:t></w:r></w:p>`;

function expectFirstSave(value: OoxmlPart, entry: DeflatedEntry): void {
  const first = unseen(value);
  expect(bytesOf(entry).equals(bytesOf(written(first)))).toBe(true);
  const content = Buffer.from(inflateSync(bytesOf(entry)));
  expect(content.equals(Buffer.from(serializeOoxmlPart(first)))).toBe(true);
  expect([entry.size, entry.crc]).toEqual([content.length, crcOf(content)]);
}

describe('deflated pieces', () => {
  test('one stream and one checksum come out of the pieces', () => {
    const next = random(3);
    const pieces = [0, 1, 40_000, 70_000, 5, 300_000].map((length) =>
      Uint8Array.from({ length }, () => next(20))
    );
    const entry = entryOfPieces(pieces.map(deflatePiece));
    const whole = Buffer.concat(pieces);
    expect(Buffer.from(inflateSync(bytesOf(entry))).equals(whole)).toBe(true);
    expect([entry.size, entry.crc]).toEqual([whole.length, crcOf(whole)]);
    expect(joinedCrc(crcOf(pieces[2]!), crcOf(pieces[3]!), pieces[3]!.length)).toBe(
      crcOf(Buffer.concat([pieces[2]!, pieces[3]!]))
    );
  });
});

describe('a save after an edit', () => {
  const next = random(11);
  const row = (content: string) =>
    `<w:tr><w:tc>${paragraph(content)}</w:tc><w:tc>${paragraph('x')}</w:tc></w:tr>`;
  const document = () =>
    part(
      Array.from({ length: 4000 }, () => paragraph(text(next))).join('') +
        `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${Array.from({ length: 800 }, () => row(text(next))).join('')}</w:tbl>` +
        // All the same: no block says by itself where a piece ends.
        paragraph('same').repeat(500)
    );

  /** `value` with another text in one of the blocks of `container`. */
  function typed(value: OoxmlPart, container: OoxmlElement, at: number): OoxmlPart {
    let leaf: OoxmlNode = container.children[at]!;
    while (leaf.kind !== 'text') leaf = (leaf as OoxmlElement).children.at(-1)!;
    const value_ = {
      ...(leaf.children[0] as OoxmlNode & { kind: 'textValue' }),
      value: text(next),
    };
    const edited = replaceNode(value, leaf.id, { ...leaf, children: [value_] } as OoxmlNode);
    if (!edited.ok) throw new Error('refused');
    return edited.part;
  }

  test('has the bytes of a first save, and compresses the pieces of the edit', () => {
    let value = document();
    let entry = written(value);
    expectFirstSave(value, entry);
    const firstVisits = (() => {
      const before = canonicalSerializeNodeVisits();
      written(unseen(value));
      return canonicalSerializeNodeVisits() - before;
    })();
    const versions = [value];
    for (let step = 0; step < 25; step += 1) {
      const body = bodyOf(value);
      const at = next(body.children.length - 1);
      const table = body.children.find(({ kind }) => kind === 'table') as OoxmlElement;
      const undone = step % 6 === 5;
      if (undone) value = versions[next(versions.length)]!;
      else if (step % 6 === 1) value = typed(value, table, 2 + next(table.children.length - 2));
      else if (step % 6 === 2) {
        const fresh = bodyOf(part(paragraph(text(next)))).children[0]!;
        const added = JSON.parse(
          JSON.stringify(fresh).replaceAll('"id":"', `"id":"new${step}-`)
        ) as OoxmlNode;
        const result = spliceChildren(value, body.id, { from: at, to: at }, [added]);
        if (!result.ok) throw new Error('refused');
        value = result.part;
      } else if (step % 6 === 3) {
        const result = spliceChildren(value, body.id, { from: at, to: at + 1 }, []);
        if (!result.ok) throw new Error('refused');
        value = result.part;
      } else if (body.children[at]!.kind === 'paragraph') value = typed(value, body, at);
      const known = new Set(entry.compressed);
      const before = canonicalSerializeNodeVisits();
      entry = written(value);
      const visits = canonicalSerializeNodeVisits() - before;
      if (!undone) {
        expect(entry.compressed.filter((piece) => !known.has(piece)).length).toBeLessThan(4);
        expect(visits).toBeLessThan(firstVisits / 4);
      }
      expectFirstSave(value, entry);
      versions.push(value);
    }
  });

  test('an unchanged part is not written again', () => {
    const value = part(paragraph('one'));
    const entry = written(value);
    const before = canonicalSerializeNodeVisits();
    expect(written(value)).toBe(entry);
    expect(canonicalSerializeNodeVisits()).toBe(before);
  });
});
