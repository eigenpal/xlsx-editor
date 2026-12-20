// The workload table of the formula benchmark (workbook-formulas task 7.1, design D6, "Caps" and
// "Target"). Development-only. It adapts the synthetic workloads of `workloads.ts` to the
// benchmark contract (`workload-types.ts`), one entry per `CALC_WORKLOAD_KINDS` member, in order.
//
// - `tiny`: the smallest development size of each kind, checked against `DEV_BOUNDS` before use.
// - Caps are exact. A final partial item accounts for units left after the whole items.
//   Before making a source, check every cap and the last row and column by closed form.
// - `timed()` runs the engine only, at the engine caps: the timed unit. Its result stays in the
//   worker; for a run, `exact()` checks it cell by cell against `calcAnswers`.
// - `bounded(limit)` runs `runCalcWorkload` with the one limit of its cap; `oracle()` runs
//   `passCalcWorkload` at the engine caps, which checks every result against the oracle, then
//   summarizes one more engine pass of the same workload, made without `timed`; a run summary
//   also needs the exact answers. `passCalcWorkload` keeps no result, so the summary comes from
//   that deterministic pass; the digest equality of the work check binds the two.
// - `prepare` refuses a workload whose counts of every cap (`calcCounts`) pass any `MAX_*` value.
// - The closed forms (`unitsAt`, `resultsAt`, `capSize`) generate nothing at the requested size.
import { ENGINE_CAPS, type Limit } from '../../../packages/server/src/formula-engine/engine-limits';
import { buildFormulaGraph } from '../../../packages/server/src/formula-engine/graph';
import { runFormulas } from '../../../packages/server/src/formula-engine/run';
import { summarizeGraph, summarizeRun } from './summary';
import type { Measured, PreparedWorkload, Workload, WorkloadSize } from './workload-types';
import type {
  CalculatedValue,
  FormulaResult,
} from '../../../packages/server/src/formula/formula-values';
import type { RunResult } from '../../../packages/server/src/formula-engine/run';
import { SHEET } from './source';
import {
  CALC_NOW,
  CALC_WORKLOAD_KINDS,
  calcAnswers,
  calcCounts,
  passCalcWorkload,
  type CalcWorkload,
  type CalcWorkloadKind,
  assertDevUnits,
  calcExpected,
  calcResultsAt,
  calcUnitsAtCap,
  calcWorkloadAt,
  calcWorkload,
  runCalcWorkload,
} from './workloads';

/** The smallest development size of each kind: its units are at least 2. */
export const TINY_SIZES: Readonly<Record<CalcWorkloadKind, number>> = Object.freeze({
  'formula-cells': 100,
  'build-code-units': 1,
  'graph-references': 10,
  'step-nodes': 10,
  'step-range-cells': 50,
  'step-graph-entries': 100,
  'step-text-units': 1,
  'text-code-units': 1,
});

// Express the table size in individual units. The generator alone converts this count to
// repeated items and a final partial item. No source construction is needed for evidence.
export const capSize = calcUnitsAtCap;
const sizeOf = (kind: CalcWorkloadKind, size: WorkloadSize): number =>
  size === 'tiny' ? calcExpected(kind, TINY_SIZES[kind]) : capSize(kind);

const sameValue = (a: CalculatedValue, b: FormulaResult): boolean =>
  a.kind === b.kind && JSON.stringify(a) === JSON.stringify(b);

/** The run results equal the answers of the workload shape, cell by cell, and nothing more. */
function exactRun(w: CalcWorkload, run: Extract<RunResult, { status: 'done' }>): boolean {
  const answers = calcAnswers(w);
  let count = 0;
  for (const [sheet, cells] of run.results)
    for (const [ref, result] of cells) {
      count++;
      const answer = sheet === SHEET ? answers.get(ref) : undefined;
      if (answer === undefined || !sameValue(answer, result)) return false;
    }
  return count === answers.size;
}

/** The timed unit of a workload: the engine only, at the engine caps, with no oracle check. */
export function timedOf(w: CalcWorkload): Measured | Limit {
  if (w.phase === 'build') {
    const r = buildFormulaGraph(w.source);
    return r.status === 'done'
      ? {
          status: 'done',
          units: r.work[w.cap],
          work: r.work,
          summarize: () => summarizeGraph(r.graph),
          exact: () => false,
        }
      : r;
  }
  const r = runFormulas(w.source, w.dirty(), { now: CALC_NOW });
  return r.status === 'done'
    ? {
        status: 'done',
        units: r.work[w.cap],
        work: r.work,
        summarize: () => summarizeRun(r),
        exact: () => exactRun(w, r),
      }
    : r;
}

/**
 * The counts of every cap of one pass, from the workload shape (`calcCounts`), within every
 * `MAX_*` value, and the count of its own cap equal to `expected`. Else the workload would reach
 * another cap first, or its closed forms disagree: `prepare` refuses it.
 */
function checkCounts(w: CalcWorkload): void {
  const counts = calcCounts(w);
  for (const [, { max, cap }] of ENGINE_CAPS)
    if (!Number.isSafeInteger(counts[cap]) || counts[cap] > max) throw new Error('caps-counts');
  if (counts[w.cap] !== w.expected) throw new Error('caps-counts');
}

function prepareKind(kind: CalcWorkloadKind, size: WorkloadSize): PreparedWorkload {
  const units = sizeOf(kind, size);
  if (size === 'tiny') assertDevUnits(kind, units);
  const w = calcWorkloadAt(kind, units);
  checkCounts(w);
  return {
    expectedWork: calcCounts(w),
    size: units,
    units: w.expected,
    granularity: 1,
    results: calcResultsAt(kind, units),
    timed: () => timedOf(w),
    bounded(limit: number) {
      const r = runCalcWorkload(w, limit);
      return r.status === 'done' ? { status: 'done' } : r;
    },
    oracle() {
      try {
        if (passCalcWorkload(w).status !== 'done') return null;
        const again = timedOf(w);
        if (again.status !== 'done') return null;
        if (w.phase === 'run' && !again.exact()) return null;
        return again.summarize();
      } catch {
        return null;
      }
    },
  };
}

export const BENCH_WORKLOADS: readonly Workload[] = Object.freeze(
  CALC_WORKLOAD_KINDS.map((kind) => {
    const probe = calcWorkload(kind, 1);
    return Object.freeze({
      id: kind,
      unit: probe.phase,
      cap: probe.cap,
      double: false,
      granularity: 1,
      sizeOf: (size: WorkloadSize) => sizeOf(kind, size),
      unitsAt: (n: number) => n,
      resultsAt: (n: number) => calcResultsAt(kind, n),
      prepare: (size: WorkloadSize) => prepareKind(kind, size),
    });
  })
);
