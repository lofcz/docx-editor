// What the old driver still lays out, by feature.
//
// A story with a feature that the page filler does not place yet goes to the old driver as a
// whole. The route is counted, so the corpus says what is left. This file goes with the driver.

export type LegacyFlowFeature = 'anchored-drawings' | 'positioned-tables' | 'frames';

/** Stories by the feature that kept them on the old driver, and those that the flow laid out. */
export const flowRoutes = new Map<LegacyFlowFeature | 'flow', number>();

export const countRoute = (route: LegacyFlowFeature | 'flow'): void =>
  void flowRoutes.set(route, (flowRoutes.get(route) ?? 0) + 1);
