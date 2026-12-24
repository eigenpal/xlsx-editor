/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The caps of the formula engine (design D6 of the change `workbook-formulas`, task 3.3). Each
// cap is a fixed count, never a time, so a result is the same on every machine. Each cap is one
// `MAX_*` constant, one `EngineCap` member, and one camelCase field of `EngineLimits`, as
// `ResourceLimits` of `packages/ooxml-core/src/limits.ts` has. Task 7.1 calibrates these
// per-pass limits with the isolated workloads in scripts/bench/calc-graph.
//
// ECMA-376 Part 1, 18.17.5.1 describes cell reference limits. The project sets the
// following resource limits independently of the size of the referenced grid.

/** The most formula cells of one graph. */
export const MAX_FORMULA_CELLS = 12_500;
/** The most code units that one graph build tokenizes. */
export const MAX_BUILD_CODE_UNITS = 250_000;
/** The most references that one graph build indexes. */
export const MAX_GRAPH_REFERENCES = 40_000;
/**
 * The most steps of one run: one node evaluated, one cell that a range read examines, one graph
 * entry checked, or one code unit that a text operation reads, writes, or compares.
 */
export const MAX_RUN_STEPS = 200_000;
/** The most code units of text results in one run. */
export const MAX_TEXT_CODE_UNITS = 8_000_000;

/** The cap that a build or a run reached. */
export type EngineCap =
  'formula-cells' | 'build-code-units' | 'graph-references' | 'run-steps' | 'text-code-units';

/** Work charged during one successful build or run, including the build for that run. */
export type EngineWork = Readonly<Record<EngineCap, number>>;

/** One field for each cap. A value can only lower its cap (`resolveEngineLimits`). */
export interface EngineLimits {
  readonly maxFormulaCells: number;
  readonly maxBuildCodeUnits: number;
  readonly maxGraphReferences: number;
  readonly maxRunSteps: number;
  readonly maxTextCodeUnits: number;
}

/** The result of a build or a run that reached a cap: no results. */
export interface Limit {
  readonly status: 'limit';
  readonly cap: EngineCap;
}

/** The `MAX_*` constant and the `EngineCap` of each field. */
export const ENGINE_CAPS: ReadonlyMap<keyof EngineLimits, { max: number; cap: EngineCap }> =
  new Map([
    ['maxFormulaCells', { max: MAX_FORMULA_CELLS, cap: 'formula-cells' }],
    ['maxBuildCodeUnits', { max: MAX_BUILD_CODE_UNITS, cap: 'build-code-units' }],
    ['maxGraphReferences', { max: MAX_GRAPH_REFERENCES, cap: 'graph-references' }],
    ['maxRunSteps', { max: MAX_RUN_STEPS, cap: 'run-steps' }],
    ['maxTextCodeUnits', { max: MAX_TEXT_CODE_UNITS, cap: 'text-code-units' }],
  ]);

/**
 * The limits of a build or a run (design D6). Each value resolves as `resolveLimits` of
 * ooxml-core does, other than for a value below 1: a finite value is floored, and a value below
 * 1 after the floor (0.5, 0, or negative), `NaN`, an infinite value, or a value that is not a
 * number takes the `MAX_*` constant. Then the smaller of the value and the constant applies, so
 * a value can lower a cap and never raises or removes it.
 */
export function resolveEngineLimits(limits?: Partial<EngineLimits>): EngineLimits {
  const out = {} as Record<keyof EngineLimits, number>;
  for (const [field, { max }] of ENGINE_CAPS) {
    const raw = limits?.[field];
    const floored = typeof raw === 'number' && Number.isFinite(raw) ? Math.floor(raw) : NaN;
    out[field] = floored >= 1 ? Math.min(floored, max) : max;
  }
  return Object.freeze(out);
}

/** A cancelled or exhausted workbook job must pass through input readers unchanged. */
export class CalculationStopped extends Error {}

/** Thrown inside the engine when a count would pass its cap; the build or the run returns `Limit`. */
export class CapReached {
  constructor(readonly cap: EngineCap) {}
}

/**
 * The step count and the text count of one run. Each charge comes before its work: a charge
 * that would pass the cap throws `CapReached` and counts nothing, so the last permitted unit is
 * the cap itself. A run starts its step count at the steps of `reachFormulas` (design D6).
 */
export class RunCounter {
  steps: number;
  textUnits = 0;
  readonly maxSteps: number;
  readonly maxTextUnits: number;

  constructor(limits: EngineLimits, steps = 0) {
    this.maxSteps = limits.maxRunSteps;
    this.maxTextUnits = limits.maxTextCodeUnits;
    if (!Number.isSafeInteger(steps) || steps < 0 || steps > this.maxSteps)
      throw new CapReached('run-steps');
    this.steps = steps;
  }

  /** Count `units` steps, or throw when they would pass the step cap. */
  step(units = 1): void {
    if (!Number.isSafeInteger(units) || units < 0 || units > this.maxSteps - this.steps)
      throw new CapReached('run-steps');
    this.steps += units;
  }

  /** Count `units` code units of text results, or throw when they would pass the text cap. */
  text(units: number): void {
    if (!Number.isSafeInteger(units) || units < 0 || units > this.maxTextUnits - this.textUnits)
      throw new CapReached('text-code-units');
    this.textUnits += units;
  }
}
