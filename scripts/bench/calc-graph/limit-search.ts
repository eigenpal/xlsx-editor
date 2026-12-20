// A bounded search of the smallest limit that passes, for the boundary controls of the formula
// engine bench (design D6 of the change `workbook-formulas`, task 7.1). Development-only.
//
// The engine clips a limit to its `MAX_*` constant (`resolveEngineLimits`), so no limit above the
// cap can pass where the cap does not, for example when another cap stops the pass first. The
// search checks the pass at the cap first and refuses there; then it bisects [1, cap]. It makes
// at most `searchCalls(cap)` passes, and never doubles a bound.

/** The most passes that `smallestPassingLimit` makes for `max`: one at `max`, then a bisection. */
export function searchCalls(max: number): number {
  return 1 + Math.ceil(Math.log2(max));
}

/**
 * The smallest limit in [1, max] at which `pass` succeeds, for a `pass` that keeps succeeding
 * above it. Throws when `pass(max)` fails: no limit that the engine accepts can pass.
 */
export function smallestPassingLimit(pass: (limit: number) => boolean, max: number): number {
  if (!Number.isSafeInteger(max) || max < 1) throw new Error(`max ${max}`);
  if (!pass(max)) throw new Error(`no pass at the cap ${max}`);
  let lo = 1;
  let hi = max;
  while (lo < hi) {
    const mid = lo + Math.floor((hi - lo) / 2);
    if (pass(mid)) hi = mid;
    else lo = mid + 1;
  }
  return hi;
}
