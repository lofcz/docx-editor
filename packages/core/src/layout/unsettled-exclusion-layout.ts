// Stories whose wrap reflow ran out of passes and show the layout of their last pass.
//
// Such a story opens, but some text may wrap around where an object sat one pass earlier.

let warned = false;

/** Says once per process that a wrap reflow stopped before it settled. */
export function noteUnsettledExclusionReflow(passes: number): void {
  if (warned) return;
  warned = true;
  console.warn(
    `[docx-editor] Text wrap around anchored objects did not settle in ${passes} layout passes. ` +
      'Some text may wrap around an earlier position of an object.'
  );
}
