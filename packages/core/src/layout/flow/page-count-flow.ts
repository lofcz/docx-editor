// The pages of a document whose headers or footers can take another height with the number of its
// pages (NUMPAGES, ECMA-376 Part 1, 17.16.5.42).
//
// The pages are counted with the headers that the file holds. Where a header or footer has
// another height with that count, a second flow fills the pages with the heights of that count.
// Its own number of pages asks for nothing more: nine pages with a low footer and ten with a high
// one can both be right, and starting from the file makes the answer the same after every edit.

import type { FillPage } from './page-filler.ts';
import {
  sameList,
  StoryFlow,
  type FlowStory,
  type PageHolds,
  type StoryPage,
} from './story-flow.ts';

/** The story with the environments of a page count, or of the text that the file holds. */
export type CountedStory = (pageCount: number | undefined) => FlowStory;

/** For `StoryFlow.follow`, with the environments of a page count. */
export type CountedHolds = (pageCount: number | undefined) => PageHolds | undefined;

interface Counted {
  readonly flow: StoryFlow;
  readonly pageCount: number;
  readonly rooms: FlowStory['rooms'];
}

export class PageCountFlow {
  private readonly saved: StoryFlow;
  private counted: Counted | null = null;
  private holds: CountedHolds = () => undefined;
  /** The second flow has not seen the version before this one. */
  private skipped = false;
  /** The pages of the current version were counted, and the second flow follows that count. */
  private isCounted = false;

  /** `of`: the flow of the same story to go on from. It keeps its pages. */
  constructor(
    private story: CountedStory,
    private readonly fillPage: FillPage,
    of?: PageCountFlow
  ) {
    this.saved = of?.saved.copy() ?? new StoryFlow(story(undefined), fillPage);
    if (!of) return;
    this.counted = of.counted && { ...of.counted, flow: of.counted.flow.copy() };
    this.holds = of.holds;
    this.skipped = of.skipped;
    this.isCounted = of.isCounted;
  }

  /** The same pages, for a version to go on from while this flow stays with its own. */
  copy(): PageCountFlow {
    return new PageCountFlow(this.story, this.fillPage, this);
  }

  /** The rooms of the headers in the file are those of the version before. */
  follow(story: CountedStory, holds: CountedHolds = () => undefined): void {
    this.story = story;
    this.holds = holds;
    this.saved.follow(story(undefined), false, holds(undefined));
    this.skipped = !this.isCounted;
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
    this.counted = { flow: this.goOn(story, pageCount), pageCount, rooms: story.rooms };
  }

  private goOn(story: FlowStory, pageCount: number): StoryFlow {
    const last = this.counted;
    const sameRooms = !!last?.rooms && sameList(last.rooms, story.rooms);
    // What a page has from its text was compared with the version before, at the same count.
    if (!last || (story.sizedByText && (this.skipped || !sameRooms)))
      return new StoryFlow(story, this.fillPage);
    last.flow.follow(story, !sameRooms, this.holds(pageCount));
    return last.flow;
  }
}
