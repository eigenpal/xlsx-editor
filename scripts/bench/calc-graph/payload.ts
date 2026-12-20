// The trusted capsule payload of the formula benchmark study (workbook-formulas task 7.1, design
// D6, "Target"; server-workbook-calculation design section 6). Test-only: it lives under
// `scripts/`, so no package build includes it. Never pin it for untrusted work.
//
// It accepts no input from outside this file. A `compute` revision only selects one entry of the
// fixed workload table and one operation:
//
//   revision = REVISION_BASE + op * 0x100 + size * 0x80 + index
//
// - op 0, `prepare`: build the synthetic source of the workload, outside any timed window. It
//   stays in this worker for the next operations. Any earlier source and result are released.
// - op 1, `measure`: release any held result, then run the timed unit once with the engine's own
//   caps. A limit or a throw fails the operation. The result stays held for `verify` or
//   `confirm`.
// - op 2, `verify`: summarize the held result and check it against the exact answers, release
//   it, then run the work check (`work-check.ts`): the closed forms, an oracle-checked pass, a
//   reference pass with the same digest, and the two bounded passes. It then reports four work
//   records, in the order of `VERIFY_RECORDS`.
// - op 3, `confirm`: the held result of the last `measure` has the summary that `verify` bound.
//   It releases the result. The slowdown window ends with it.
// - size 0 is `caps`, size 1 is `tiny`; index is the table position.
//
// Any other revision, an index outside the table, or an operation without the state it needs
// throws. The worker holds at most one source and one result. Metering reports start, work,
// complete, refused, cancel and fail records through the gate's test-only `meter`, as
// `scripts/server-limits/payload.ts` does.
import type {
  OperationRequest,
  PayloadControl,
  PayloadModule,
} from '../../../packages/server/src/isolation/gate';
import {
  type CapsuleHandlers,
  OPERATION_OK,
} from '../../../packages/server/src/supervisor/capsule';
import { capsuleRun } from '../../../packages/server/src/supervisor/capsule-payload';
import { METER_KINDS } from '../../server-diagnostics/worker-meter';
import { checkWork, sameWork } from './work-check';
import { BENCH_WORKLOADS } from './workload-table';
import type { ResultSummary } from './summary';
import type { Measured, PreparedWorkload, Workload, WorkloadSize } from './workload-types';

export const REVISION_BASE = 0x2000;
export const BENCH_OPS = Object.freeze({ prepare: 0, measure: 1, verify: 2, confirm: 3 } as const);
export type BenchOp = keyof typeof BENCH_OPS;
const OP_NAMES: readonly BenchOp[] = ['prepare', 'measure', 'verify', 'confirm'];
const SIZES: readonly WorkloadSize[] = ['caps', 'tiny'];

export interface BenchRoute {
  readonly op: BenchOp;
  readonly size: WorkloadSize;
  readonly index: number;
}

/** The revision of one operation. Throws for a value outside the codec. */
export function benchRevision(route: BenchRoute): number {
  const op = BENCH_OPS[route.op];
  const size = SIZES.indexOf(route.size);
  if (
    op === undefined ||
    size < 0 ||
    !Number.isInteger(route.index) ||
    route.index < 0 ||
    route.index > 0x7f
  )
    throw new RangeError('route');
  return REVISION_BASE + op * 0x100 + size * 0x80 + route.index;
}

/** The route of a revision, or null. */
export function routeOf(revision: unknown, tableLength: number): BenchRoute | null {
  if (typeof revision !== 'number' || !Number.isSafeInteger(revision)) return null;
  const offset = revision - REVISION_BASE;
  if (offset < 0 || offset >= OP_NAMES.length * 0x100) return null;
  const op = OP_NAMES[offset >> 8];
  const size = SIZES[(offset >> 7) & 1];
  const index = offset & 0x7f;
  if (index >= tableLength) return null;
  return { op, size, index };
}

/** The records of one verify operation, in order. */
export const VERIFY_RECORDS = ['size', 'units', 'results', 'digest'] as const;

interface Held {
  readonly index: number;
  readonly size: WorkloadSize;
  readonly prepared: PreparedWorkload;
  measured: Measured | null;
  bound: ResultSummary | null;
}

/**
 * The handlers over one workload table. One prepared workload and one result per worker.
 * `report` receives the bound counts of a verify operation, in the order of `VERIFY_RECORDS`.
 */
export function createBenchHandlers(
  table: readonly Workload[] = BENCH_WORKLOADS,
  report: (value: number) => void = () => {}
): CapsuleHandlers {
  let held: Held | null = null;
  return {
    compute({ revision }) {
      const route = routeOf(revision, table.length);
      if (route === null) throw new Error('revision');
      const workload = table[route.index]!;
      if (route.op === 'prepare') {
        held = null;
        held = {
          index: route.index,
          size: route.size,
          prepared: workload.prepare(route.size),
          measured: null,
          bound: null,
        };
        return 0;
      }
      const h = held;
      if (h === null || h.index !== route.index || h.size !== route.size)
        throw new Error('not-prepared');
      if (route.op === 'measure') {
        h.measured = null;
        const r = h.prepared.timed();
        if (r.status !== 'done') throw new Error('limit');
        // Repeats overwrite the prior result. Check every charge before keeping it.
        if (!sameWork(workload, h.prepared, r)) throw new Error('units');
        h.measured = r;
        return 0;
      }
      const measured = h.measured;
      if (measured === null) throw new Error('not-measured');
      const summary = measured.summarize();
      if (route.op === 'confirm') {
        h.measured = null;
        if (
          h.bound === null ||
          summary.results !== h.bound.results ||
          summary.digest !== h.bound.digest
        )
          throw new Error('confirm');
        return 0;
      }
      const exact = measured.exact();
      // Release the timed result before the boundary passes.
      h.measured = null;
      const checked = checkWork(workload, h.prepared, route.size, {
        ...summary,
        units: measured.units,
        exact,
      });
      if (!checked.ok) throw new Error('work');
      h.bound = summary;
      report(checked.size);
      report(checked.units);
      report(checked.results);
      report(checked.digest);
      return 0;
    },
  };
}

type MeterWrite = (op: OperationRequest, kind: 1 | 2 | 3 | 4 | 5 | 6, value: number) => void;

/**
 * The payload `run` with meter records around each operation: start, the work records of a
 * verify operation, then one end record.
 */
export function meteredBenchRun(
  write: MeterWrite,
  table: readonly Workload[] = BENCH_WORKLOADS
): PayloadModule['run'] {
  return (control: PayloadControl) => {
    let active: OperationRequest | undefined;
    return capsuleRun(
      createBenchHandlers(table, (value) => {
        if (active) write(active, METER_KINDS.work, value);
      })
    )({
      ...control,
      operations: (handler) =>
        control.operations(async (op) => {
          active = op;
          write(op, METER_KINDS.start, 0);
          try {
            const code = await handler(op);
            write(op, code === OPERATION_OK ? METER_KINDS.complete : METER_KINDS.refused, 0);
            return code;
          } catch (error) {
            const cancelled = error instanceof Error && error.message === 'cancelled';
            write(op, cancelled ? METER_KINDS.cancel : METER_KINDS.fail, 0);
            throw error;
          } finally {
            active = undefined;
          }
        }),
    });
  };
}

/** The bundle entry. Records reach the gate meter only in a test-meter gate build. */
export const run: PayloadModule['run'] = (control) =>
  meteredBenchRun((_op, kind, value) => {
    control.meter?.(kind, value);
  })(control);
