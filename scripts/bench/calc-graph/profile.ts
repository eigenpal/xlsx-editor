// The pinned profile of the formula benchmark study (workbook-formulas task 7.1, design D6,
// "Caps" and "Target"; server-workbook-calculation design section 6 for the worker group).
// ECMA-376 is silent on server resources and timings: the design makes them project decisions.
//
// The values are literals from the design text. A test compares them with the owning modules
// (`engine-limits.ts`, `isolation/limits.ts`), so a drift in either place fails. The study
// evidence quotes `PROFILE_ID` and `profileSha256()`; the launcher refuses any other pin.
import { createHash } from 'node:crypto';
import { BENCH_WORKLOADS } from './workload-table';

export const PROFILE_ID = 'calc-graph/design-d6/2';

export const BENCH_PROFILE = Object.freeze({
  /** The `MAX_*` constants of design D6, as `engine-limits.ts` sets them. */
  caps: Object.freeze({
    'formula-cells': 12_500,
    'build-code-units': 250_000,
    'graph-references': 40_000,
    'run-steps': 200_000,
    'text-code-units': 8_000_000,
  }),
  // The graph or result summary of each exact input. Both measured passes must agree
  // with these values, even if the same incorrect summary appears in both passes.
  results: Object.freeze({
    'formula-cells': 4432904095182187,
    'build-code-units': 493976856102499,
    'graph-references': 631496322178573,
    'step-nodes': 4267749696921586,
    'step-range-cells': 1325319359867350,
    'step-graph-entries': 432471011286209,
    'step-text-units': 6484799506277604,
    'text-code-units': 23097235631576,
  }),
  /** The worker CPU quota of each pass, for one period of `cpuPeriodMicros`. */
  cpuPeriodMicros: 100_000,
  passes: Object.freeze({
    normal: Object.freeze({ cpuQuotaMicros: 100_000 }),
    'slowdown-4x': Object.freeze({ cpuQuotaMicros: 25_000 }),
  }),
  /** The worker group of design section 6, read from outside while the worker is live. */
  worker: Object.freeze({ memoryMaxBytes: 1_073_741_824, swapMaxBytes: 0, pidsMax: 64 }),
  /**
   * Design D6: the controlled calibration target of a build and full run, at normal speed. It
   * applies to the timed unit of every workload at its cap: a build, or a run with its build.
   */
  calibrationMs: 250,
  /**
   * A workload is judged for slowdown when its normal window used at least this much CPU: under
   * a quarter quota it then spans at least four periods.
   */
  judgeUsageMicros: 100_000,
  /** The CPU that a slowdown window aims at: the repeats of one timed operation that reach it. */
  windowUsageMicros: 400_000,
  /** Use the CPU of the first repeats once to extend a short normal window. */
  windowSizing: 'extend-once',
  /** The most timed operations of one slowdown window. */
  maxRepeats: 80,
  /** The least wall-time ratio of the slowdown pass to the normal pass, per workload. */
  minSlowdownRatio: 3,
  /** The workload ids of the table, in order. A changed table is a new profile digest. */
  workloads: Object.freeze(
    BENCH_WORKLOADS.map((w) => `${w.id}:${w.unit}:${w.cap}:${w.double ? 'double' : 'real'}`)
  ),
});

export type BenchProfile = typeof BENCH_PROFILE;

/** JSON with sorted keys, so the digest does not depend on property order. */
export function canonicalJson(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(',')}]`;
  const keys = Object.keys(value).sort();
  return `{${keys
    .map((k) => `${JSON.stringify(k)}:${canonicalJson((value as Record<string, unknown>)[k])}`)
    .join(',')}}`;
}

/** The SHA-256 of the canonical profile, in lowercase hex. */
export function profileSha256(profile: unknown = BENCH_PROFILE): string {
  return createHash('sha256')
    .update(canonicalJson({ id: PROFILE_ID, profile }))
    .digest('hex');
}
