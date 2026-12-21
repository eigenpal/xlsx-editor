// Generated action reports for the tests of this folder. Each report comes from the real
// collector (`../action/collector.ts`) with an injected clock, so it has the full event lifecycle
// that every reader checks (`checkReport`, `../action/reconcile.ts`): a start record for each
// action and span, one terminal record each, consecutive sequence numbers and span ordinals, and
// cache events that add up to their summary. `generateReport` refuses to return a report that
// fails `checkReport`, so a test that wants an inconsistent report must break a valid one itself.
//
// The default case follows the initial work inventory of diagnostics.md, "Initial work
// inventory": a numerical commit on a grid of `rows` rows and 20 columns measures one row, visits
// `rows - 1` cached row heights and builds one worksheet index of `rows * 20` cells. The values
// are synthetic: no workbook, measurement or private input enters them. Test-side only.

import { createActionCollector, type ActionCollector } from '../action/collector.ts';
import { checkReport } from '../action/reconcile.ts';
import {
  REPORT_LIMITS,
  type ActionReport,
  type Instrumentation,
  type LifecycleState,
  type Mode,
  type Owner,
  type Phase,
  type Profile,
  type Unit,
} from '../action/schema.ts';

/** A writable copy of a report, for tests that break one field. */
export type Mutable<T> = { -readonly [K in keyof T]: T[K] extends object ? Mutable<T[K]> : T[K] };

/** One generated unit of work in each sample. */
export interface WorkSpec {
  readonly phase: Phase;
  readonly owner: Owner;
  readonly caller: string;
  readonly read: string | null;
  readonly counter: string;
  readonly unit: Unit;
  /** The mode of the work. Default `committed`. */
  readonly mode?: Mode | null;
  /** The count of sample `i`, or null when sample `i` records no such work. */
  readonly count: (i: number) => number | null;
}

export interface CaseSpec {
  readonly case: string;
  /** The work of the root action of each sample. */
  readonly work: readonly WorkSpec[];
  /** The work of one child action of each sample, after the work of the root. */
  readonly child?: readonly WorkSpec[];
  /** The callers that the case lists. Default: each caller of its work, sorted, at most 64. */
  readonly callers?: readonly string[];
  /** The terminal state of the root of sample `i`. Default `completed`. */
  readonly end?: (i: number) => LifecycleState;
  /** The kind of the root of sample `i`. Default the case ID. */
  readonly kind?: (i: number) => string;
  /** False runs the actions and writes no case record. Default true. */
  readonly listed?: boolean;
  /** The samples of this case. Default the samples of the run. */
  readonly samples?: number;
  /** The case `complete` flag. Default true. */
  readonly complete?: boolean;
}

export interface KitOptions {
  readonly rows?: number;
  readonly samples?: number;
  readonly seed?: number;
  readonly digest?: string | null;
  readonly profile?: Profile;
  readonly instrumentation?: Instrumentation;
  readonly cases?: readonly CaseSpec[];
  /**
   * `action` leaves the root of the last sample of the last case open. `span` leaves the first
   * span of that sample open, so its action has outstanding work.
   */
  readonly open?: 'action' | 'span';
}

/** The SHA-256 of an imaginary generated grid. Only its shape matters. */
export const GRID_DIGEST = 'a'.repeat(64);

/** The work of one numerical commit on a grid of `rows` rows. */
export function commitWork(rows: number): WorkSpec[] {
  return [
    {
      phase: 'transact',
      owner: 'editor',
      caller: 'editor.commit',
      read: null,
      counter: 'transactions',
      unit: 'call',
      count: () => 1,
    },
    {
      phase: 'index',
      owner: 'store',
      caller: 'store.transact',
      read: 'store.sheet-index',
      counter: 'builds',
      unit: 'build',
      count: () => 1,
    },
    {
      phase: 'index',
      owner: 'store',
      caller: 'store.transact',
      read: 'store.sheet-index',
      counter: 'cells',
      unit: 'cell',
      count: () => rows * 20,
    },
    {
      phase: 'layout',
      owner: 'layout',
      caller: 'layout.row-offsets',
      read: 'layout.row-heights',
      counter: 'rows-measured',
      unit: 'row',
      count: () => 1,
    },
    {
      phase: 'layout',
      owner: 'layout',
      caller: 'layout.row-offsets',
      read: 'layout.row-heights',
      counter: 'rows-cached',
      unit: 'row',
      count: () => rows - 1,
    },
  ];
}

/** `work` with the spec of `counter` replaced by `patch`. */
export function withCounter(
  work: readonly WorkSpec[],
  counter: string,
  patch: Partial<WorkSpec>
): WorkSpec[] {
  return work.map((unit) => (unit.counter === counter ? { ...unit, ...patch } : unit));
}

/** `work` without the spec of `counter`. */
export const withoutCounter = (work: readonly WorkSpec[], counter: string): WorkSpec[] =>
  work.filter((unit) => unit.counter !== counter);

/** Records the work of one action: one span for each owner, caller, phase and mode. */
function record(
  c: ActionCollector,
  action: number,
  work: readonly WorkSpec[],
  i: number,
  builds: Map<string, boolean>,
  leaveOpen: boolean
): void {
  const spans = new Map<string, number>();
  for (const unit of work) {
    const count = unit.count(i);
    if (count === null) continue;
    const mode = unit.mode === undefined ? 'committed' : unit.mode;
    const group = `${unit.owner}|${unit.caller}|${unit.phase}|${mode ?? ''}`;
    let span = spans.get(group);
    if (span === undefined) {
      span = c.openSpan(action, {
        owner: unit.owner,
        caller: unit.caller,
        phase: unit.phase,
        mode,
        generation: i + 1,
      });
      spans.set(group, span);
    }
    // A build of a cacheable read is a miss that builds and admits one entry. A later build of
    // the same read first drops the earlier entry.
    if (unit.read !== null && unit.counter === 'builds' && unit.unit === 'build' && count > 0) {
      const warm = builds.get(unit.read) === true;
      for (let b = 0; b < count; b += 1)
        c.cacheBuild(unit.owner, unit.read, b === 0 ? 'started' : 'retried');
      c.cacheRequest(span, {
        owner: unit.owner,
        read: unit.read,
        input: 0,
        generation: i + 1,
        outcome: 'miss',
        reason: warm ? 'changed-input' : 'cold',
        invalidation: warm ? 'row-change' : null,
        chargedBytes: 64,
        releasedBytes: warm ? 64 : 0,
        chargeMethod: 'structural-v1',
      });
      for (let b = 0; b < count; b += 1) c.cacheBuild(unit.owner, unit.read, 'completed');
      c.cacheEntries({
        owner: unit.owner,
        read: unit.read,
        admitted: 1,
        chargeMethod: 'structural-v1',
        chargedBytes: 64,
        releasedBytes: warm ? 64 : 0,
        invalidated: warm ? 1 : 0,
      });
      builds.set(unit.read, true);
    }
    c.work(span, unit.counter, unit.unit, count, {
      read: unit.read,
      durationMs: unit.unit === 'ms' ? count : null,
    });
  }
  const open = [...spans.values()];
  for (const [n, span] of open.entries()) if (!(leaveOpen && n === 0)) c.closeSpan(span);
}

/** A complete report of the generated cases that passes `checkReport`. */
export function generateReport(options: KitOptions = {}): Mutable<ActionReport> {
  const rows = options.rows ?? 500;
  const samples = options.samples ?? 3;
  const cases = options.cases ?? [{ case: 'grid.commit', work: commitWork(rows) }];
  let time = 0;
  const c = createActionCollector({
    clock: () => (time += 1),
    run: {
      revision: 'worktree',
      profile: options.profile ?? 'happy-dom',
      instrumentation: options.instrumentation ?? 'counters',
      capabilities: [],
      fixture: {
        id: `grid.${rows}`,
        digest: options.digest === undefined ? GRID_DIGEST : options.digest,
      },
      seed: options.seed ?? 7,
      viewport: { width: 1400, height: 800 },
      warmup: 1,
      samples,
    },
  });
  try {
    const builds = new Map<string, boolean>();
    cases.forEach((spec, n) => {
      const count = spec.samples ?? samples;
      for (let i = 0; i < count; i += 1) {
        const last = n === cases.length - 1 && i === count - 1;
        const root = c.startAction(spec.kind?.(i) ?? spec.case);
        record(c, root, spec.work, i, builds, last && options.open === 'span');
        if (spec.child) {
          const child = c.startAction(spec.case, { parent: root });
          record(c, child, spec.child, i, builds, false);
          c.endAction(child, 'completed');
        }
        if (!(last && options.open === 'action')) c.endAction(root, spec.end?.(i) ?? 'completed');
      }
      if (spec.listed === false) return;
      const callers = [...new Set([...spec.work, ...(spec.child ?? [])].map((u) => u.caller))];
      c.addCase({
        case: spec.case,
        route: `${spec.case}.enter`,
        callers: [...(spec.callers ?? callers.sort().slice(0, REPORT_LIMITS.items))],
        checks: [`${spec.case}.value`],
        adapter: 'core',
        state: 'editable',
        variant: 'base',
        expected: 'ok',
        actual: 'ok',
        complete: spec.complete ?? true,
      });
    });
    const report = c.report();
    const check = checkReport(report);
    if (!check.ok) throw new Error(`report kit: invalid report: ${check.errors.join('; ')}`);
    // A JSON round trip gives the plain, writable data that a reader receives from a file.
    return JSON.parse(JSON.stringify(report)) as Mutable<ActionReport>;
  } finally {
    c.dispose();
  }
}
