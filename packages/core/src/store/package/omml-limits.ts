// Work limits for untrusted OMML and linear-math input.

/**
 * Work limits for one equation. Past any of them, the equation shows its text instead.
 *
 * `maxNodes` counts OMML elements and text values. At 2048, a 16 by 16 matrix whose runs each
 * carry `w:rPr` font and italic properties draws, and the worst equation at the limit
 * (about 680 structures) still projects and lays out in tens of milliseconds
 * (`equation-limit-cost.test.ts`). `maxDepth` and `maxTextLength` bound nesting and the text
 * that a fallback collects.
 */
export const DEFAULT_OMML_LIMITS = Object.freeze({
  maxDepth: 24,
  maxNodes: 2048,
  maxTextLength: 512,
});

/** Shared work limits for untrusted OMML and linear-math input. */
export interface OmmlLimits {
  readonly maxDepth?: number;
  readonly maxNodes?: number;
  readonly maxTextLength?: number;
}

/** Work limits with every default applied. @internal */
export interface ResolvedOmmlLimits {
  readonly maxDepth: number;
  readonly maxNodes: number;
  readonly maxTextLength: number;
}

/** `limits` with a default for each missing or invalid value. */
export function resolveOmmlLimits(limits: OmmlLimits | undefined): ResolvedOmmlLimits {
  const positiveInteger = (value: number | undefined, fallback: number): number =>
    Number.isSafeInteger(value) && value! > 0 ? value! : fallback;
  return {
    maxDepth: positiveInteger(limits?.maxDepth, DEFAULT_OMML_LIMITS.maxDepth),
    maxNodes: positiveInteger(limits?.maxNodes, DEFAULT_OMML_LIMITS.maxNodes),
    maxTextLength: positiveInteger(limits?.maxTextLength, DEFAULT_OMML_LIMITS.maxTextLength),
  };
}
