// The layout settings of a document that decide where pages end. They hold for the whole story,
// so a filler is made with them once, and a change of one makes a new flow source.

import type { PageFault } from './page-fault.ts';

export interface FlowRules {
  /** `w:compatSetting` `compatibilityMode`, read through `hasCompatibilityRule`. */
  readonly compatibilityMode: number | undefined;
  /**
   * The space after a paragraph and the space before the next one add up, instead of joining to
   * the larger one: `w:doNotUseHTMLParagraphAutoSpacing` (CT_OnOff, ECMA-376 Part 1, 17.15.3).
   */
  readonly spacesAddUp: boolean;
  /**
   * The paragraph mark after a last page break goes on the next page:
   * `w:splitPgBreakAndParaMark` (CT_OnOff, ECMA-376 Part 4, 14.8.3.38).
   */
  readonly markFollowsPageBreak: boolean;
  /**
   * Told of a page that these rules could not fill. The page then gives up some of them
   * (`page-fault.ts`). Without it, such a page throws, and so it does when the answer is false.
   */
  readonly onFault?: (fault: PageFault) => boolean | void;
}
