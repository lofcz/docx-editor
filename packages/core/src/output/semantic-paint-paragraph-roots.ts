import type {
  BlockFragmentRecord,
  PageRecord,
  ParagraphFragmentRecord,
} from '../layout/semantic-records.ts';
import { sameContent } from '../layout/flow/view/same-content.ts';
import { changedPageParts } from './semantic-paint-page-diff.ts';
import { sameDataWithin } from './semantic-paint-record-equality.ts';
import {
  planPlainParagraphTextPatch,
  reconcileParagraphChildren,
} from './semantic-paint-paragraph-children.ts';
import { planStructuralRoots } from './semantic-paint-structural-roots.ts';
import type { RetainedPage } from './semantic-paint-retained.ts';

/**
 * Reserve a page only if the host can keep its loans across these child replacements.
 * @public
 */
export type PreserveParagraphRoots = (
  pageIndex: number,
  accepts: (changedRoots: ReadonlySet<HTMLElement>, structural?: boolean) => boolean,
  /** The original position of a borrowed body fragment. Keep this marker until after paint. */
  homeOf?: (root: HTMLElement) => ChildNode
) => boolean;

/** Called before a paint that can move or replace elements a host borrowed. */
export type BeforePaint = ((
  retainedPages: ReadonlySet<number>,
  preserveParagraphRoots: PreserveParagraphRoots
) => void) & {
  /** The hosts need no call when only text in place changes: every element stays. */
  readonly keepsText?: boolean;
};

/** Keep the block roots only when each painted paragraph can keep its existing outer element. */
function planParagraphRootPaint(
  prior: RetainedPage,
  page: PageRecord,
  scale: number,
  paint: (fragment: ParagraphFragmentRecord) => HTMLElement
) {
  const { content, blocks } = prior;
  if (
    !content ||
    !blocks ||
    content.parentElement !== prior.element ||
    prior.record.fragments.length !== page.fragments.length
  )
    return null;
  const nextBlocks = new Map<BlockFragmentRecord, HTMLElement>();
  const updates = new Map<HTMLElement, HTMLElement | (() => void)>();
  let previous: HTMLElement | undefined;
  for (let i = 0; i < page.fragments.length; i++) {
    const from = prior.record.fragments[i]!;
    const to = page.fragments[i]!;
    if (from.id !== to.id || from.kind !== to.kind) return null;
    const root = blocks.get(from);
    if (
      !root ||
      !content.contains(root) ||
      !root.classList.contains(
        to.kind === 'paragraph' ? 'docx-paragraph-fragment' : 'docx-table-fragment'
      ) ||
      (previous && previous.compareDocumentPosition(root) !== root.DOCUMENT_POSITION_FOLLOWING)
    )
      return null;
    previous = root;
    const identity = to.kind === 'paragraph' ? root.dataset.paragraphId : root.dataset.tableId;
    if (
      identity !== (to.kind === 'paragraph' ? to.paragraphId : to.tableId) ||
      root.dataset.fragmentIndex !== String(to.fragmentIndex)
    )
      return null;
    const known = sameContent(from, to);
    // A block that moved needs a new top, which only the structural plan writes.
    if (known && from.box.y !== to.box.y) return null;
    if (!known && !sameDataWithin(from, to, 20000)) {
      if (to.kind !== 'paragraph' || from.kind !== 'paragraph') return null;
      const patch = planPlainParagraphTextPatch(root, from, to, scale);
      if (patch) {
        updates.set(root, patch);
      } else {
        const fresh = paint(to);
        if (
          root.attributes.length !== fresh.attributes.length ||
          Array.from(fresh.attributes).some((attr) => root.getAttribute(attr.name) !== attr.value)
        )
          return null;
        updates.set(root, fresh);
      }
    }
    nextBlocks.set(to, root);
  }
  return {
    changedRoots: new Set(updates.keys()),
    apply() {
      for (const [root, update] of updates) {
        if (typeof update === 'function') update();
        else reconcileParagraphChildren(root, update);
      }
      return nextBlocks;
    },
  };
}

/** Offer whole pages to every observer. Only a host that requests roots pays for a partial-page plan. */
export function prepareParagraphRootPaint(
  container: HTMLElement,
  /** The sheets that this paint fills. */
  pages: readonly PageRecord[],
  /** The last paint of a sheet at the same place, or undefined to paint it anew. */
  priorOf: (page: PageRecord) => RetainedPage | undefined,
  /** False when the control layer changed: a page then keeps its blocks, but not its sheet. */
  keepsSheets: boolean,
  scale: number,
  beforePaint: (retained: ReadonlySet<number>, preserve: PreserveParagraphRoots) => void,
  paint: (
    page: PageRecord,
    fragment: BlockFragmentRecord,
    previousTable?: HTMLElement
  ) => HTMLElement
) {
  type Plan = NonNullable<ReturnType<typeof planParagraphRootPaint>>;
  const reserved = new Map<number, Plan>();
  const structuralPages = new Set<number>();
  const declinedPages = new Set<number>();
  const retained = new Set<number>();
  const byIndex = new Map(pages.map((page) => [page.index, page]));
  for (const page of keepsSheets ? pages : []) {
    const prior = priorOf(page);
    if (prior?.record === page && prior.materialized) retained.add(page.index);
  }
  const plans = new Map<number, Plan | null>();
  let accepting = true;
  try {
    beforePaint(retained, (index, accepts, homeOf) => {
      if (!accepting || retained.has(index) || declinedPages.has(index)) return false;
      const granted = reserved.get(index);
      if (granted) {
        const structural = structuralPages.has(index);
        if (structural && !homeOf) return false;
        // Each observer owns its own loans. A later observer can return them without
        // revoking an earlier observer's accepted plan and retained DOM.
        return accepts(granted.changedRoots, structural);
      }
      let plan = plans.get(index);
      const page = byIndex.get(index);
      const prior = page && priorOf(page);
      if (!page || !prior?.materialized || prior.element.parentElement !== container) return false;
      // Chrome can change while the sheet keeps every body block.
      if (prior.record === page) return accepts(new Set());
      const delta = changedPageParts(prior.record, page);
      if (!delta?.blocks || delta.furniture) return false;
      if (plan === undefined) {
        plan = delta.controls
          ? null
          : planParagraphRootPaint(prior, page, scale, (fragment) => paint(page, fragment));
        plans.set(index, plan);
      }
      if (!plan && homeOf) {
        const structural = planStructuralRoots(
          prior,
          page,
          (fragment, table) => paint(page, fragment, table),
          homeOf,
          scale
        );
        if (!structural) return false;
        if (!accepts(structural.changedRoots, true)) {
          declinedPages.add(index);
          return false;
        }
        reserved.set(index, structural);
        structuralPages.add(index);
        return true;
      }
      if (!plan) return false;
      if (!accepts(plan.changedRoots)) {
        declinedPages.add(index);
        return false;
      }
      reserved.set(index, plan);
      return true;
    });
  } finally {
    accepting = false;
  }
  return { pages: reserved, declined: declinedPages };
}
