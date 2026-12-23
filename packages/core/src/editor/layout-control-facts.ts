// What an edit asks about the content controls of the whole document, joined up the page tree.

import { pageFold } from '../layout/flow/view/page-fold.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import type { SemanticLayout } from '../layout/semantic-records.ts';

const checkboxes = pageFold<readonly string[]>({
  empty: [],
  of: ({ contentControls = [] }) =>
    contentControls.flatMap(({ id, controlType }) => (controlType === 'checkbox' ? id : [])),
  join: (left, right) =>
    left.length && right.length ? [...left, ...right] : left.length ? left : right,
});

const prompts = pageFold<boolean>({
  empty: false,
  of: ({ contentControls = [] }) => contentControls.some(({ placeholder }) => placeholder),
  join: (left, right) => left || right,
});

/** The checkboxes on the pages, in order. One that goes on over a page appears again. */
export const checkboxControlsIn = (layout: SemanticLayout): readonly string[] =>
  checkboxes(pagesOf(layout));

/** Whether any control on the pages shows its prompt instead of content. */
export const showsPrompt = (layout: SemanticLayout): boolean => prompts(pagesOf(layout));
