// The pages of a document whose headers or footers can take another height with the number of its
// pages (NUMPAGES, ECMA-376 Part 1, 17.16.5.42).
//
// The pages are counted with the headers that the file holds. Where a header or footer has
// another height with that count, a second flow fills the pages with the heights of that count.
// Its own number of pages asks for nothing more: nine pages with a low footer and ten with a high
// one can both be right, and starting from the file makes the answer the same after every edit.

import type { FillPage } from './page-filler.ts';
import { StoryFlow, type FlowStory, type StoryPage } from './story-flow.ts';

/** The story with the environments of a page count, or of the text that the file holds. */
export type CountedStory = (pageCount: number | undefined) => FlowStory;

export class PageCountFlow {
  private readonly saved: StoryFlow;
  private counted: { readonly flow: StoryFlow; readonly pageCount: number } | null = null;
  /** The pages of the current version were counted, and the second flow follows that count. */
  private isCounted = false;

  constructor(
    private story: CountedStory,
    private readonly fillPage: FillPage
  ) {
    this.saved = new StoryFlow(story(undefined), fillPage);
  }

  follow(story: CountedStory): void {
    this.story = story;
    this.saved.follow(story(undefined));
    this.isCounted = false;
  }

  /** The flow that the document shows. Until the pages are counted again, the one it showed. */
  get shown(): StoryFlow {
    return this.counted?.flow ?? this.saved;
  }

  /** The count that sizes the headers of `shown`, for the sheets around its pages. */
  get pageCount(): number | undefined {
    return this.counted?.pageCount;
  }

  get settled(): boolean {
    return this.saved.settled && this.isCounted && this.shown.settled;
  }

  /** Fill one open page. Answers -1 when all pages are settled. */
  step(): number {
    const at = this.saved.step();
    if (at >= 0) return at;
    if (!this.isCounted) this.count();
    return this.counted?.flow.step() ?? -1;
  }

  pages(): readonly StoryPage[] {
    return this.shown.pages();
  }

  private count(): void {
    this.isCounted = true;
    const pageCount = this.saved.pages().length;
    const story = this.story(pageCount);
    if (this.saved.holdsIn(story)) {
      this.counted = null;
      return;
    }
    const flow = this.counted?.flow ?? new StoryFlow(story, this.fillPage);
    if (this.counted) flow.follow(story, true);
    this.counted = { flow, pageCount };
  }
}
