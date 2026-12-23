// The warm moves the first structural edit's memo population off the keystroke. When it runs is
// the writer's rest (`writer-rest.test.ts`); here: its order, and what ends it.

import { describe, expect, test } from 'bun:test';
import { createDerivationPrewarmSteps, prewarmDerivations } from '../derivation-prewarm.ts';
import { readOoxmlPart, usedParaIds, type OoxmlPart } from '../../store/index.ts';

/** A rest that takes a step when the test says so. */
function manualRest() {
  let step: (() => boolean) | null = null;
  return {
    workAtRest(next: () => boolean) {
      step = next;
      return () => void (step = null);
    },
    turn(): void {
      if (step?.()) step = null;
    },
    works: () => step !== null,
  };
}

describe('prewarmDerivations', () => {
  test('runs the steps in order and ends', () => {
    const rest = manualRest();
    const ran: number[] = [];
    prewarmDerivations(rest, [() => ran.push(0), () => ran.push(1)], () => true);
    expect(ran).toEqual([]);
    rest.turn();
    expect(ran).toEqual([0]);
    rest.turn();
    expect(ran).toEqual([0, 1]);
    expect(rest.works()).toBe(false);
  });

  test('stops between steps the moment shouldRun answers no', () => {
    const rest = manualRest();
    const ran: number[] = [];
    let allowed = true;
    prewarmDerivations(rest, [() => ran.push(0), () => ran.push(1)], () => allowed);
    rest.turn();
    allowed = false;
    rest.turn();
    expect(ran).toEqual([0]);
    expect(rest.works()).toBe(false);
  });

  test('a step that throws ends the warm and nothing else', () => {
    const rest = manualRest();
    const ran: number[] = [];
    prewarmDerivations(
      rest,
      [
        () => {
          throw new Error('derivation failed');
        },
        () => ran.push(1),
      ],
      () => true
    );
    expect(() => rest.turn()).not.toThrow();
    expect(rest.works()).toBe(false);
    expect(ran).toEqual([]);
  });
});

describe('createDerivationPrewarmSteps', () => {
  const XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p w14:paraId="1A2B3C4D"><w:r><w:t>alpha</w:t></w:r></w:p>
    <w:p w14:paraId="2B3C4D5E"><w:r><w:t>beta</w:t></w:r></w:p>
  </w:body>
</w:document>`;

  function loadPart(): OoxmlPart {
    const result = readOoxmlPart(XML, { name: '/word/document.xml', contentType: 'app/xml' });
    if (!result.ok) throw new Error(result.reason);
    return result.part;
  }

  test('the steps run the real derivations and warm the same memo a mint reads', () => {
    const part = loadPart();
    const steps = createDerivationPrewarmSteps(() => part);
    expect(steps.length).toBeGreaterThanOrEqual(3);
    for (const step of steps) step();
    // Warmed means: the set the first split will mint against is already derived, and a
    // repeat read hands back the identical object instead of re-walking.
    expect(usedParaIds(part.root)).toBe(usedParaIds(part.root));
    expect([...usedParaIds(part.root)].sort()).toEqual(['1A2B3C4D', '2B3C4D5E']);
  });
});
