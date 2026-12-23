// What the old driver still lays out, by feature.
//
// The old driver is a temporary guest. A story with a feature that the page filler does not
// handle yet goes to it as a whole, and its pages enter the same page tree. The route is
// counted, so the corpus says what is left. The core is done when this list is empty and
// `layoutBlocksPass`, layout sessions and flow checkpoints are deleted.

export const LEGACY_FLOW_FEATURES = [
  'plain-text',
  'tables',
  'sections',
  'headers',
  'footnotes',
  'endnotes',
  'columns',
  'anchored-drawings',
  'positioned-tables',
  'frames',
  'character-headers',
  'page-count-headers',
  'reservations',
  'folding',
  // Lists that depend on what stands before them (`StoryFacts.listExceptions`): the numbers of the
  // whole story come from a walk.
  'walked-lists',
] as const;

export type LegacyFlowFeature = (typeof LEGACY_FLOW_FEATURES)[number];

/** Why one story took the old driver. Empty: the page filler lays it out. */
export type FlowRoute = ReadonlySet<LegacyFlowFeature>;
