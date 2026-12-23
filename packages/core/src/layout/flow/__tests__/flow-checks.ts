// What must hold for the pages of any story, whatever the filler. Every step of the build runs
// these checks on its own source.

import { sameFlowToken } from '../flow-token.ts';
import { numberAfter, type PageEntry } from '../page-entry.ts';
import { PageFlow, type FlowSource } from '../page-flow.ts';

export function settle(flow: PageFlow<unknown>, limit = 100_000): number {
  let steps = 0;
  while (flow.step() >= 0) if ((steps += 1) > limit) throw new Error('The flow does not settle.');
  return steps;
}

/** The pages without their ids: what two layouts of the same story must have in common. */
export function pagesOf<Content>(flow: PageFlow<Content>): readonly unknown[] {
  return [...flow.entries.iterate()].map((entry) => {
    if (entry.kind === 'gap') return 'gap';
    const { id: _id, dirty: _dirty, reads: _reads, ...page } = entry;
    return page;
  });
}

/** Throws unless the settled pages form one chain and equal a fresh layout. */
export function checkSettled<Content>(flow: PageFlow<Content>, source: FlowSource<Content>): void {
  if (!flow.settled) throw new Error('not settled');
  let end = source.start;
  let index = 0;
  for (const entry of flow.entries.iterate()) {
    const page = entry as PageEntry<Content>;
    if (page.kind !== 'page' || !sameFlowToken(page.start, end))
      throw new Error(`page ${index} does not start where the page before it ends`);
    const number = page.restart ?? numberAfter(flow.entries.before(index));
    if (page.parity !== undefined && page.parity !== (number & 1))
      throw new Error(`page ${index} was filled for another parity`);
    end = page.end;
    index += 1;
  }
  const fresh = new PageFlow(source);
  settle(fresh);
  const [now, wanted] = [pagesOf(flow), pagesOf(fresh)].map((pages) =>
    pages.map((page) => JSON.stringify(page))
  );
  if (now!.length !== wanted!.length)
    throw new Error(`${now!.length} pages, not ${wanted!.length}`);
  now!.forEach((page, at) => {
    if (page !== wanted![at]) throw new Error(`page ${at}\n${page}\nfresh\n${wanted![at]}`);
  });
}
