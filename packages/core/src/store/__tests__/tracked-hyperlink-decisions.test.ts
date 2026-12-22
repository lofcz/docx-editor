import { expect, test } from 'bun:test';
import {
  TreeDocumentStore,
  prepareTrackedRunOrigins,
  sealTrackedRunOrigins,
  withPart,
} from '../index.ts';
import { canonicalOoxmlFingerprint } from '../package/ooxml-serialize.ts';
import { readOoxmlPart, serializeOoxmlPart } from '../package/ooxml-tree.ts';
import { ADA, apply, paragraphId, part } from './tracked-edit-fixture.ts';
for (const styled of [false, true])
  for (const [value, start, end] of [
    ['Original', 0, 8],
    ['word word word', 5, 9],
    ['A𝛼éZ', 1, 5],
  ] as const)
    test(`tracked hyperlink copies accept and reject to the plain result ${value}/${start}/${end}/${styled}`, () => {
      const before = part(
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${value}</w:t></w:r></w:p>`
      );
      const prepared = prepareTrackedRunOrigins(before, paragraphId(before), [{ start, end }]);
      const store = new TreeDocumentStore(prepared.part);
      const operation = {
        op: 'insertHyperlink',
        paragraphId: paragraphId(before),
        start,
        end,
        anchor: 'target',
        ...(styled ? { styleId: 'Hyperlink' } : {}),
        revision: ADA,
      } as const;
      const result = store.transact((ctx) => {
        if (!ctx.apply(operation)) throw Error('Tracked insertion refused.');
        if (prepared.scope)
          ctx.applyPackage((pkg) =>
            withPart(
              pkg,
              sealTrackedRunOrigins(
                pkg.parts.get(before.name)!,
                paragraphId(before),
                prepared.scope!,
                before
              )
            )
          );
      });
      if (!result.ok) throw Error(result.reason);
      const pending = store.part;
      for (const decision of ['accept', 'reject'] as const) {
        const decided = apply(pending, {
          op: decision === 'accept' ? 'acceptAllRevisions' : 'rejectAllRevisions',
        });
        const expected =
          decision === 'accept' ? apply(before, { ...operation, revision: undefined }) : before;
        expect(canonicalOoxmlFingerprint(decided)).toBe(canonicalOoxmlFingerprint(expected));
        const reopened = readOoxmlPart(serializeOoxmlPart(decided), {
          name: decided.name,
          contentType: decided.contentType,
        });
        if (!reopened.ok) throw Error(reopened.reason);
        expect(canonicalOoxmlFingerprint(reopened.part)).toBe(canonicalOoxmlFingerprint(expected));
      }
    });
