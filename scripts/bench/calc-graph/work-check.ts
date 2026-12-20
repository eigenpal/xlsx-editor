// The deterministic work check of the formula benchmark (workbook-formulas task 7.1, design D6,
// "Target": "Gate routine checks on deterministic work counts"). Development-only.
//
// The check binds three things to the closed forms of the workload, in one worker:
// 1. the summary of the timed result itself, which the caller passes in and has released: its
//    result count must be the closed-form count, a run must have the exact answers, and an
//    oracle-checked pass made without `timed` must give the same digest, so a timed call that
//    skipped or changed work fails;
// 2. the units: the bounded pass at `units` finishes and checks the oracle, and the pass at
//    `units - 1` stops at exactly that cap. A value below 1 does not lower a cap
//    (`resolveEngineLimits`), so `units` must be at least 2;
// 3. the size: at size `caps`, the worker must charge exactly the configured maximum.
import {
  ENGINE_CAPS,
  type EngineCap,
  type EngineLimits,
} from '../../../packages/server/src/formula-engine/engine-limits';
import type { ResultSummary } from './summary';
import {
  MAX_WORKLOADS,
  type Measured,
  type PreparedWorkload,
  WORKLOAD_ID,
  type Workload,
  type WorkloadSize,
} from './workload-types';

/** The `EngineLimits` field and the `MAX_*` value of each cap. */
export const CAP_FIELDS: ReadonlyMap<EngineCap, { field: keyof EngineLimits; max: number }> =
  new Map([...ENGINE_CAPS].map(([field, { max, cap }]) => [cap, { field, max }]));

// A repeat replaces the previous result. Compare all counts before the replacement,
// including build work for a run. Two distinct workloads may use the same number of steps.
export function sameWork(w: Workload, p: PreparedWorkload, result: Measured): boolean {
  if (result.units !== p.units) return false;
  if (w.double) return true;
  if (!result.work || !p.expectedWork) return false;
  for (const { cap } of ENGINE_CAPS.values()) {
    if (result.work[cap] !== p.expectedWork[cap]) return false;
  }
  return true;
}

export type WorkProblem =
  | 'size-mismatch'
  | 'units-mismatch'
  | 'results-mismatch'
  | 'answer-mismatch'
  | 'units-invalid'
  | 'units-not-at-cap'
  | 'not-done-at-units'
  | 'not-limited-below'
  | 'wrong-cap'
  | 'threw';

export type WorkCheck =
  { readonly ok: true } | { readonly ok: false; readonly reason: WorkProblem };

/** The counts that a successful check bound. */
export interface BoundWork {
  readonly size: number;
  readonly units: number;
  readonly results: number;
  readonly digest: number;
}

/**
 * Check one prepared workload against the summary of its timed result. Fixed codes only. The
 * oracle pass runs after the timed result was released, then the two bounded passes.
 */
export function checkWork(
  w: Workload,
  p: PreparedWorkload,
  size: WorkloadSize,
  measured: ResultSummary & { readonly units: number; readonly exact: boolean }
): ({ readonly ok: true } & BoundWork) | { readonly ok: false; readonly reason: WorkProblem } {
  const cap = CAP_FIELDS.get(w.cap);
  if (!cap || !Number.isSafeInteger(p.units) || p.units < 2 || p.units > cap.max)
    return { ok: false, reason: 'units-invalid' };
  if (!Number.isSafeInteger(p.granularity) || p.granularity < 1 || p.granularity !== w.granularity)
    return { ok: false, reason: 'units-invalid' };
  if (p.size !== w.sizeOf(size)) return { ok: false, reason: 'size-mismatch' };
  if (p.units !== w.unitsAt(p.size)) return { ok: false, reason: 'units-mismatch' };
  if (p.results !== w.resultsAt(p.size) || measured.results !== p.results)
    return { ok: false, reason: 'results-mismatch' };
  if (size === 'caps' && p.units !== cap.max) return { ok: false, reason: 'units-not-at-cap' };
  try {
    // A run binds its own timed result to the exact answers. Both units bind it to an
    // oracle-checked pass, made without `timed`, through the result count and the digest.
    if (w.unit === 'run' && !measured.exact) return { ok: false, reason: 'answer-mismatch' };
    const reference = p.oracle();
    if (
      reference === null ||
      reference.results !== measured.results ||
      reference.digest !== measured.digest
    )
      return { ok: false, reason: 'answer-mismatch' };
    const at = p.bounded(p.units);
    if (at.status !== 'done') return { ok: false, reason: 'not-done-at-units' };
    const below = p.bounded(p.units - 1);
    if (below.status !== 'limit') return { ok: false, reason: 'not-limited-below' };
    if (below.cap !== w.cap) return { ok: false, reason: 'wrong-cap' };
  } catch {
    return { ok: false, reason: 'threw' };
  }
  if (measured.units !== p.units) return { ok: false, reason: 'units-mismatch' };
  return {
    ok: true,
    size: p.size,
    units: measured.units,
    results: p.results,
    digest: measured.digest,
  };
}

export type TableProblem =
  'table-empty' | 'table-too-large' | 'id-invalid' | 'id-repeated' | 'cap-unknown';

/** Check a workload table: fixed ids, unique, known caps, at most `MAX_WORKLOADS`. */
export function checkTable(table: readonly Workload[]): TableProblem | null {
  if (table.length === 0) return 'table-empty';
  if (table.length > MAX_WORKLOADS) return 'table-too-large';
  const ids = new Set<string>();
  for (const w of table) {
    if (!WORKLOAD_ID.test(w.id)) return 'id-invalid';
    if (ids.has(w.id)) return 'id-repeated';
    ids.add(w.id);
    if (!CAP_FIELDS.has(w.cap)) return 'cap-unknown';
  }
  return null;
}
