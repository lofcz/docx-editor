import { expect, test } from 'bun:test';
import {
  applyTreeOp,
  canonicalOoxmlFingerprint,
  readOoxmlPackage,
  serializeOoxmlPart,
  validateOoxmlPart,
  withPart,
  writeOoxmlPackage,
  type OoxmlNode,
  type OoxmlPackage,
  type OoxmlPart,
} from '../index.ts';
import { runWithTransactionActor } from '../package/actor-scoped-ids.ts';
import {
  zipDoc,
  openStore,
  captureOneJournal,
  replayAndCompare,
} from './canonical-primitive-journal-coverage-support.ts';

const p = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>';
function fixture(
  action: 'accept' | 'reject',
  properties: boolean,
  leading: boolean,
  keepColumns: boolean,
  nested = false
) {
  const owner =
      '<w:tc>' +
      (properties ? '<w:tcPr><w:shd w:fill="EEEEEE"/><x:keep x:val="retained"/></w:tcPr>' : '') +
      p('Keep') +
      '</w:tc>',
    content = nested
      ? '<w:sdt><w:sdtPr/><w:sdtContent>' + p('Gone') + '</w:sdtContent></w:sdt>'
      : p('Gone'),
    removed =
      '<w:tc><w:tcPr><w:shd w:fill="BBBBBB"/><x:sourceKeep x:val="original"><x:nested/></x:sourceKeep><w:' +
      (action === 'accept' ? 'cellDel' : 'cellIns') +
      ' w:id="9" w:author="Teacher"/></w:tcPr>' +
      content +
      '</w:tc>';
  return zipDoc({
    extraXmlns: 'xmlns:x="urn:test"',
    body:
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>' +
      (leading ? removed + owner : owner + removed) +
      '</w:tr>' +
      (keepColumns
        ? '<w:tr><w:tc>' + p('One') + '</w:tc><w:tc>' + p('Two') + '</w:tc></w:tr>'
        : '') +
      '</w:tbl>' +
      p('Tail'),
  });
}
const nodes = (node: OoxmlNode): OoxmlNode[] => [
  node,
  ...(node.kind === 'textValue' ? [] : node.children.flatMap(nodes)),
];
const main = (pkg: OoxmlPackage) => pkg.parts.get(pkg.mainDocumentPart)!;
function resolve(part: OoxmlPart, action: 'accept' | 'reject', actor?: string) {
  const result = runWithTransactionActor(actor, () =>
    applyTreeOp(part, { op: action === 'accept' ? 'acceptAllRevisions' : 'rejectAllRevisions' })
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}
function word(pkg: OoxmlPackage) {
  const read = readOoxmlPackage(writeOoxmlPackage(pkg));
  if (!read.ok) throw new Error(read.reason);
  return canonicalOoxmlFingerprint(main(read.package));
}
for (const action of ['accept', 'reject'] as const)
  for (const properties of [false, true])
    for (const leading of [false, true])
      for (const keepColumns of [false, true])
        test(
          'a shared table decision and a solo one write the same document; ' +
            [action, properties, leading, keepColumns],
          () => {
            const read = readOoxmlPackage(fixture(action, properties, leading, keepColumns));
            if (!read.ok) throw new Error(read.reason);
            const pkg = read.package,
              before = main(pkg),
              original = serializeOoxmlPart(before);
            const expected = word(withPart(pkg, resolve(before, action)));
            for (const actor of ['alice', 'bob']) {
              const after = resolve(before, action, actor),
                all = nodes(after.root),
                spans = all.filter((node) => node.localName === 'gridSpan');
              expect(validateOoxmlPart(after)).toEqual({ ok: true });
              expect(new Set(all.map((node) => node.id)).size).toBe(all.length);
              expect(spans).toHaveLength(keepColumns ? 1 : 0);
              if (properties) expect(serializeOoxmlPart(after)).toContain('x:val="retained"');
              expect(word(withPart(pkg, after))).toBe(expected);
            }
            expect(serializeOoxmlPart(before)).toBe(original);
          }
        );

test('a resolved cell merge writes one vertical merge per cell and keeps the other properties', () => {
  const bytes = zipDoc({
    body:
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
      ['rest', 'cont']
        .map(
          (value) =>
            '<w:tr><w:tc><w:tcPr><w:shd w:fill="EEEEEE"/><w:cellMerge w:id="9" w:author="Teacher" w:vMerge="' +
            value +
            '"/></w:tcPr>' +
            p(value) +
            '</w:tc></w:tr>'
        )
        .join('') +
      '</w:tbl>',
  });
  const read = readOoxmlPackage(bytes);
  if (!read.ok) throw new Error(read.reason);
  const before = main(read.package);
  for (const actor of ['alice', 'bob']) {
    const after = resolve(before, 'accept', actor);
    expect(nodes(after.root).filter((node) => node.localName === 'vMerge')).toHaveLength(2);
    expect(nodes(after.root).filter((node) => node.localName === 'shd')).toHaveLength(2);
    expect(validateOoxmlPart(after)).toEqual({ ok: true });
  }
});

for (const action of ['accept', 'reject'] as const)
  for (const properties of [false, true])
    for (const nested of [false, true])
      for (const leading of [false, true])
        for (const keepColumns of [false, true])
          test(
            'transferred properties and removed controls retain replayable original slots; ' +
              [action, properties, nested, leading, keepColumns],
            () => {
              const bytes = fixture(action, properties, leading, keepColumns, nested),
                source = openStore(bytes),
                replica = openStore(bytes),
                captured = captureOneJournal(source, () =>
                  source.transact(
                    { kind: 'body' },
                    (context) => {
                      context.apply({
                        op: action === 'accept' ? 'acceptAllRevisions' : 'rejectAllRevisions',
                      });
                    },
                    { actorId: 'alice' }
                  )
                );
              expect(captured.result.ok).toBe(true);
              expect(captured.journal).not.toBeNull();
              expect(
                captured.journal!.effects.some(
                  (effect) => effect.kind === 'spliceChildren' && effect.deleteCount > 0
                )
              ).toBe(true);
              replayAndCompare(replica, source, captured.journal!);
            }
          );
