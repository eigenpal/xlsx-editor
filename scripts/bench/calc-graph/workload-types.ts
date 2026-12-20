// The contract between the formula benchmark and its synthetic workloads (workbook-formulas task
// 7.1, design D6, "Caps" and "Target"). Development-only. The caps and the timing target are
// project decisions of design D6; ECMA-376 is silent on them.
//
// A workload builds one synthetic `CellSource` outside the timed window (`prepare`) and then
// runs one timed unit (`timed`): one graph build or one run, with the engine caps. Its result
// stays in the worker until the work check summarizes it (`summary.ts`). It takes no input:
// every size is a constant of the workload. Its actual counters must match the workload.
// With the limit of `cap` set to `units`, `bounded` finishes and checks the
// oracle; with `units - 1`, it stops at exactly `cap` (`work-check.ts`). `oracle` makes its own
// engine pass, never through `timed`, so a changed or skipped timed call cannot pass as its own
// reference.
import type {
  EngineCap,
  EngineWork,
  Limit,
} from '../../../packages/server/src/formula-engine/engine-limits';
import type { ResultSummary } from './summary';

/** `tiny` for routine checks and tests; `caps` for the controlled study only. */
export type WorkloadSize = 'tiny' | 'caps';
export const WORKLOAD_SIZES: readonly WorkloadSize[] = Object.freeze(['tiny', 'caps']);

/** The most workloads in one table: the evidence keeps at most this many samples a pass. */
export const MAX_WORKLOADS = 16;

/** A done timed result, held in the worker until the work check summarizes it. */
export interface Measured {
  readonly status: 'done';
  /** Actual work of this execution. Only test doubles may omit these counters. */
  readonly work?: EngineWork;
  /** Units charged to this cap by this execution. */
  readonly units: number;
  summarize(): ResultSummary;
  /**
   * The oracle check of this result itself: for a run, every result equals the answer of its
   * cell, from the workload shape (`calcAnswers`), and no other result exists. For a build, false
   * here: the work check binds a build through its digest and an oracle-checked pass.
   */
  exact(): boolean;
}

export interface PreparedWorkload {
  /** Independent closed-form counts for all five caps, before source construction. */
  readonly expectedWork?: EngineWork;
  /** The scaling parameter that `prepare` used: `Workload.sizeOf` of the requested size. */
  readonly size: number;
  /**
   * The exact count of `cap` units of the timed unit. At size `caps`, exactly the configured maximum.
   */
  readonly units: number;
  /** The units that one more size step adds. 1 when every count is reachable. */
  readonly granularity: number;
  /** The results that a done pass gives and the oracle checks: cells of a run, formulas of a build. */
  readonly results: number;
  /** The timed unit: `buildFormulaGraph` or `runFormulas`, engine only, at the engine caps. */
  timed(): Measured | Limit;
  /** One pass with the limit of `cap` lowered to `limit`. A done pass checks the oracle. */
  bounded(limit: number): { readonly status: 'done' } | Limit;
  /**
   * One pass at the engine caps, made without `timed`, whose graph or results the oracle checks:
   * its summary, or null on any difference or limit.
   */
  oracle(): ResultSummary | null;
}

export interface Workload {
  /** A fixed id: lowercase letters, digits and `-`. */
  readonly id: string;
  readonly unit: 'build' | 'run';
  /** The cap that the timed unit reaches exactly. */
  readonly cap: EngineCap;
  /** A test double. A controlled study refuses a double. */
  readonly double: boolean;
  /** The units that one more size step adds. */
  readonly granularity: number;
  /** The scaling parameter of a size, by closed form, with no generation. */
  sizeOf(size: WorkloadSize): number;
  /** The units of `cap` at a scaling parameter, by closed form. */
  unitsAt(n: number): number;
  /** The checked results at a scaling parameter, by closed form. */
  resultsAt(n: number): number;
  prepare(size: WorkloadSize): PreparedWorkload;
}

export const WORKLOAD_ID = /^[a-z][a-z0-9-]{0,47}$/;
