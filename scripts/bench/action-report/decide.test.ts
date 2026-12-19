// The absolute verdicts of the work review (`decide.ts`, `review.ts`) on generated reports
// (`report-kit.ts`). Each generated report comes from the real collector and passes
// `checkReport`. Each rule has a positive case and a negative control: a report that breaks the
// rule must change the verdict.

import { describe, expect, test } from 'bun:test';

import { checkReport } from '../action/reconcile.ts';
import {
  ARGUMENT_PATTERN,
  type ActionReport,
  type DecisionRecord,
  type LifecycleState,
} from '../action/schema.ts';
import { options } from '../action-runner/options.ts';
import { reproduction } from './decide.ts';
import { defineLimits, MIN_SAMPLES, type WorkLimit } from './limits.ts';
import {
  commitWork,
  generateReport,
  withCounter,
  withoutCounter,
  type Mutable,
  type WorkSpec,
} from './report-kit.ts';
import { review } from './review.ts';

type Report = Mutable<ActionReport>;

/** The terminal lifecycle record of action `action` itself. */
const endRecord = (report: Report, action: number) =>
  report.lifecycle.find((l) => l.action === action && l.span === null && l.state !== 'started')!;

/** Ends action `action` in `state` in both its record and its lifecycle record. */
function endAs(report: Report, action: number, state: LifecycleState): void {
  report.actions[action]!.state = state;
  endRecord(report, action).state = state;
}

/** The pins of the 500-row commit, as the inventory of diagnostics.md gives them. */
const COMMIT_LIMITS: WorkLimit[] = [
  {
    case: 'grid.commit',
    phase: 'layout',
    owner: 'layout',
    counter: 'rows-measured',
    unit: 'row',
    statistic: 'max',
    bound: 'exact',
    limit: 1,
    target: null,
  },
  {
    case: 'grid.commit',
    phase: 'layout',
    owner: 'layout',
    counter: 'rows-cached',
    unit: 'row',
    statistic: 'max',
    bound: 'max',
    limit: 499,
    target: null,
  },
  {
    case: 'grid.commit',
    phase: 'index',
    owner: 'store',
    counter: 'cells',
    unit: 'cell',
    statistic: 'max',
    bound: 'max',
    limit: 10_000,
    target: 10_000,
  },
];

const cellsLimit = (patch: Partial<WorkLimit> = {}): WorkLimit => ({
  ...COMMIT_LIMITS[2]!,
  ...patch,
});

const only = (decisions: readonly DecisionRecord[]): DecisionRecord => {
  expect(decisions).toHaveLength(1);
  return decisions[0]!;
};

describe('absolute limits on a consistent report', () => {
  test('the 500-row commit passes its pins with its callers and a reproduction', () => {
    const result = review(generateReport(), COMMIT_LIMITS);
    expect(result.valid).toBe(true);
    expect(result.failed).toBe(false);
    expect(result.decisions.map((d) => [d.counter, d.actual, d.outcome])).toEqual([
      ['rows-measured', 1, 'pass'],
      ['rows-cached', 499, 'pass'],
      ['cells', 10_000, 'pass'],
    ]);
    expect(result.decisions[2]!.callers).toEqual(['store.transact']);
    expect(result.decisions[2]!.reproduce).toEqual([
      '--work',
      '--case',
      'grid.commit',
      '--fixture',
      'grid.500',
      '--seed',
      '7',
      '--samples',
      '3',
      '--warmup',
      '1',
      '--json',
    ]);
    for (const token of result.decisions[2]!.reproduce) expect(token).toMatch(ARGUMENT_PATTERN);
    expect(result.errors).toEqual([]);
    expect(result.inconsistencies).toEqual([]);
  });

  test('a generated report passes the same check as every other reader', () => {
    expect(checkReport(generateReport())).toEqual({ ok: true, errors: [] });
    expect(checkReport(generateReport({ open: 'action' })).ok).toBe(true);
    expect(checkReport(generateReport({ open: 'span' })).ok).toBe(true);
  });

  test('the 2,000-row commit breaches the 500-row pins on the scaled counters only', () => {
    const result = review(generateReport({ rows: 2000 }), COMMIT_LIMITS);
    expect(result.failed).toBe(true);
    expect(result.decisions.map((d) => [d.counter, d.actual, d.outcome, d.reason])).toEqual([
      ['rows-measured', 1, 'pass', null],
      ['rows-cached', 1999, 'fail', 'over-limit'],
      ['cells', 40_000, 'fail', 'over-limit'],
    ]);
  });

  test('a counters run reproduces with --work and an events run with --trace', () => {
    const work = review(generateReport(), COMMIT_LIMITS).decisions[0]!.reproduce;
    const trace = review(generateReport({ instrumentation: 'events' }), COMMIT_LIMITS).decisions[0]!
      .reproduce;
    expect(work[0]).toBe('--work');
    expect(trace).toEqual(['--trace', ...work.slice(1)]);
    // Each reproduction is a command line that the real command accepts, in the same mode.
    expect(options(work)).toMatchObject({ mode: '--work', fixture: 'grid.500', samples: 3 });
    expect(options(trace)).toMatchObject({ mode: '--trace', fixture: 'grid.500', warmup: 1 });
    expect(options(work).cases.map((c) => c.id)).toEqual(['grid.commit']);
  });

  test('a controlled run adds no flag that the command refuses', () => {
    const tokens = review(generateReport(), COMMIT_LIMITS, { controlled: true }).decisions[0]!
      .reproduce;
    expect(tokens).not.toContain('--controlled');
    expect(() => options(tokens)).not.toThrow();
  });

  test.each(['chromium', 'bun', 'server'] as const)(
    'a %s run has no reproduction until its runner is integrated',
    (profile) => {
      for (const decision of review(generateReport({ profile }), COMMIT_LIMITS).decisions)
        expect(decision.reproduce).toEqual([]);
    }
  );

  test('a sample or warmup count that the command refuses gives no reproduction', () => {
    const run = generateReport().run;
    expect(reproduction({ ...run, samples: 100 }, 'grid.commit')).not.toEqual([]);
    expect(reproduction({ ...run, samples: 101 }, 'grid.commit')).toEqual([]);
    expect(reproduction({ ...run, samples: 0 }, 'grid.commit')).toEqual([]);
    expect(reproduction({ ...run, warmup: 10 }, 'grid.commit')).not.toEqual([]);
    expect(reproduction({ ...run, warmup: 11 }, 'grid.commit')).toEqual([]);
    expect(() => options(reproduction({ ...run, samples: 100 }, 'grid.commit'))).not.toThrow();
    expect(() => options(reproduction({ ...run, warmup: 10 }, 'grid.commit'))).not.toThrow();
  });

  test('a seed that no argument can carry fails the report and reproduces nothing', () => {
    const result = review(generateReport({ seed: 1_000_000_000 }), COMMIT_LIMITS);
    expect(result.inconsistencies).toEqual(['unbounded-argument']);
    expect(result.failed).toBe(true);
    for (const decision of result.decisions) {
      expect(decision.outcome).toBe('fail');
      expect(decision.reproduce).toEqual([]);
    }
  });
});

describe('exact boundaries', () => {
  const timing = (ms: number): WorkSpec[] => [
    {
      phase: 'paint',
      owner: 'adapter',
      caller: 'adapter.first-frame',
      read: null,
      counter: 'first-correct-frame',
      unit: 'ms',
      count: () => ms,
    },
  ];
  const under200: WorkLimit = {
    case: 'grid.type',
    phase: 'paint',
    owner: 'adapter',
    counter: 'first-correct-frame',
    unit: 'ms',
    statistic: 'max',
    bound: 'under',
    limit: 200,
    target: null,
  };
  const at = (ms: number, controlled: boolean): DecisionRecord =>
    only(
      review(generateReport({ cases: [{ case: 'grid.type', work: timing(ms) }] }), [under200], {
        controlled,
      }).decisions
    );

  test('under 200 ms: 199 passes, 200 and 201 fail on a controlled run', () => {
    expect(at(199, true).outcome).toBe('pass');
    expect([at(200, true).outcome, at(200, true).reason]).toEqual(['fail', 'over-limit']);
    expect(at(201, true).outcome).toBe('fail');
  });

  test('an ordinary run keeps a timing breach advisory', () => {
    const result = review(generateReport({ cases: [{ case: 'grid.type', work: timing(250) }] }), [
      under200,
    ]);
    expect([result.decisions[0]!.outcome, result.decisions[0]!.reason]).toEqual([
      'warn',
      'over-limit',
    ]);
    expect(result.failed).toBe(false);
  });

  test('one slow sample cannot hide behind the others under the max statistic', () => {
    const work: WorkSpec[] = [{ ...timing(0)[0]!, count: (i) => (i === 1 ? 201 : 20) }];
    const result = review(generateReport({ cases: [{ case: 'grid.type', work }] }), [under200], {
      controlled: true,
    });
    expect([result.decisions[0]!.actual, result.decisions[0]!.outcome]).toEqual([201, 'fail']);
  });

  test('max passes at the limit and fails one above it', () => {
    const limit = cellsLimit({ target: null });
    expect(only(review(generateReport(), [{ ...limit, limit: 10_000 }]).decisions).outcome).toBe(
      'pass'
    );
    expect(only(review(generateReport(), [{ ...limit, limit: 9999 }]).decisions).outcome).toBe(
      'fail'
    );
  });

  test('an exact pin holds on each sample: a short sample cannot hide behind the maximum', () => {
    const exact = cellsLimit({ bound: 'exact', limit: 10_000, target: null });
    expect(only(review(generateReport(), [exact]).decisions).outcome).toBe('pass');
    const work = withCounter(commitWork(500), 'cells', { count: (i) => (i === 1 ? 0 : 10_000) });
    const result = review(generateReport({ cases: [{ case: 'grid.commit', work }] }), [exact]);
    const decision = only(result.decisions);
    expect([decision.actual, decision.outcome, decision.reason]).toEqual([
      0,
      'fail',
      'under-limit',
    ]);
    expect(decision.callers).toEqual(['store.transact']);
    expect(result.failed).toBe(true);
    // A short sample under a max bound is within the bound: only an exact pin catches it.
    expect(
      only(
        review(generateReport({ cases: [{ case: 'grid.commit', work }] }), [cellsLimit()]).decisions
      ).outcome
    ).toBe('pass');
  });

  test('exact fails below the pin, so a pin is tightened on purpose', () => {
    const decision = only(
      review(generateReport(), [cellsLimit({ bound: 'exact', limit: 10_001, target: null })])
        .decisions
    );
    expect([decision.outcome, decision.reason]).toEqual(['fail', 'under-limit']);
  });

  test('a target warns inside the limit and never fails the review', () => {
    const result = review(generateReport(), [cellsLimit({ limit: 20_000, target: 9999 })]);
    expect([result.decisions[0]!.outcome, result.decisions[0]!.reason]).toEqual([
      'warn',
      'over-target',
    ]);
    expect(result.failed).toBe(false);
  });
});

describe('unknown is not zero', () => {
  test('a counter with no record is unavailable, not zero, and fails the review', () => {
    const report = generateReport({
      cases: [{ case: 'grid.commit', work: withoutCounter(commitWork(500), 'cells') }],
    });
    const result = review(report, [cellsLimit()]);
    const decision = only(result.decisions);
    expect([decision.actual, decision.outcome, decision.reason]).toEqual([
      null,
      'unavailable',
      'missing-counter',
    ]);
    expect(result.failed).toBe(true);
  });

  test('a record with count 0 is a measured zero', () => {
    const report = generateReport({
      cases: [
        { case: 'grid.commit', work: withCounter(commitWork(500), 'cells', { count: () => 0 }) },
      ],
    });
    const decision = only(
      review(report, [cellsLimit({ bound: 'exact', target: null, limit: 0 })]).decisions
    );
    expect([decision.actual, decision.outcome]).toEqual([0, 'pass']);
  });

  test('a sample without the counter makes the others a lower bound', () => {
    const work = withCounter(commitWork(500), 'cells', { count: (i) => (i === 0 ? null : 10_000) });
    const report = generateReport({ cases: [{ case: 'grid.commit', work }] });
    const decision = only(review(report, [cellsLimit()]).decisions);
    expect([decision.outcome, decision.reason]).toEqual(['unavailable', 'incomplete-sample']);
  });
});

describe('incomplete evidence', () => {
  const lose = (rows: number) => {
    const report = generateReport({ rows });
    report.loss = { events: 4, bytes: 0 };
    report.complete = false;
    report.gaps = ['lost-event'];
    return report;
  };

  test('a lost record within the limit is unavailable, never a pass', () => {
    const decision = only(review(lose(500), [cellsLimit()]).decisions);
    expect([decision.outcome, decision.reason]).toEqual(['unavailable', 'lost-event']);
  });

  test('a lost record over the limit still fails: the count is a lower bound', () => {
    const decision = only(review(lose(2000), [cellsLimit()]).decisions);
    expect([decision.outcome, decision.reason]).toEqual(['fail', 'over-limit']);
  });

  test('an open action and outstanding work are incomplete samples', () => {
    const open = review(generateReport({ open: 'action' }), [cellsLimit()]);
    expect(open.inconsistencies).toEqual([]);
    expect(only(open.decisions).reason).toBe('incomplete-sample');
    expect(open.failed).toBe(true);
    const pending = review(generateReport({ open: 'span' }), [cellsLimit()]);
    expect(pending.inconsistencies).toEqual([]);
    expect(only(pending.decisions).reason).toBe('incomplete-sample');
  });

  test('an open action or outstanding work that the events contradict is inconsistent', () => {
    const open = generateReport();
    open.actions[1]!.state = null;
    open.actions[1]!.end = null;
    const pending = generateReport();
    pending.actions[2]!.outstanding = 1;
    for (const report of [open, pending]) {
      const result = review(report, [cellsLimit()]);
      expect(result.inconsistencies).toContain('reconcile');
      expect(result.errors.length).toBeGreaterThan(0);
      expect(only(result.decisions).reason).toBe('inconsistent-total');
    }
  });

  test('a complete case with fewer samples than the run declares is inconsistent', () => {
    const report = generateReport();
    report.run.samples = 4;
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toEqual(['sample-count']);
    expect([only(result.decisions).outcome, result.failed]).toEqual(['fail', true]);
  });

  test('a case with more samples than the run declares is inconsistent', () => {
    const report = generateReport({ samples: 2 });
    report.run.samples = 1;
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toEqual(['sample-count']);
    expect([only(result.decisions).reason, result.failed]).toEqual(['inconsistent-total', true]);
  });

  test('an incomplete case with fewer samples is a case finding, not an inconsistency', () => {
    const report = generateReport({
      cases: [{ case: 'grid.commit', work: commitWork(500), samples: 2, complete: false }],
    });
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toEqual([]);
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'incomplete-case' }]);
    expect(result.failed).toBe(true);
  });

  test('work of an action of no case is unattributed and blocks a pass', () => {
    const report = generateReport({
      cases: [
        { case: 'grid.commit', work: commitWork(500) },
        { case: 'grid.other', work: commitWork(500).slice(2, 3), listed: false, samples: 1 },
      ],
    });
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toEqual([]);
    expect([only(result.decisions).outcome, only(result.decisions).reason]).toEqual([
      'unavailable',
      'unattributed-work',
    ]);
  });

  test('a root of another kind is never guessed into the only case', () => {
    // The collector names the kind at the start of the action.
    const work = commitWork(500);
    const kinds = generateReport({
      cases: [{ case: 'grid.commit', work, kind: (i) => (i === 1 ? 'unknown.y' : 'grid.commit') }],
    });
    // The same change made to the action record only.
    const forged = generateReport();
    forged.actions[1]!.kind = 'unknown.y';
    for (const report of [kinds, forged]) {
      const result = review(report, [cellsLimit()]);
      expect(result.inconsistencies).toEqual(['sample-count']);
      expect(only(result.decisions).outcome).toBe('fail');
      expect(result.failed).toBe(true);
    }
    // Without a declared sample count to contradict, the work is still unattributed.
    const short = generateReport({
      cases: [
        {
          case: 'grid.commit',
          work,
          complete: false,
          kind: (i) => (i === 1 ? 'unknown.y' : 'grid.commit'),
        },
      ],
    });
    const result = review(short, [cellsLimit()]);
    expect(result.inconsistencies).toEqual([]);
    expect(only(result.decisions).actual).toBeNull();
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'incomplete-case' }]);
  });
});

describe('failed actions', () => {
  const failedFinding = (report: Report) => {
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toEqual([]);
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'failed-action' }]);
    const decision = only(result.decisions);
    expect([decision.actual, decision.outcome, decision.reason]).toEqual([
      null,
      'unavailable',
      'incomplete-sample',
    ]);
    expect(result.failed).toBe(true);
  };

  test('a sample whose root fails accepts no count', () => {
    failedFinding(
      generateReport({
        cases: [
          {
            case: 'grid.commit',
            work: commitWork(500),
            end: (i) => (i === 1 ? 'failed' : 'completed'),
          },
        ],
      })
    );
  });

  test('both terminal records of a sample set to failed fail the case', () => {
    const report = generateReport();
    endAs(report, 1, 'failed');
    expect(checkReport(report).ok).toBe(true);
    failedFinding(report);
  });

  test.each(['cancelled', 'superseded', 'transferred'] as const)(
    'a root that ends %s gives no checked sample',
    (state) => {
      const report = generateReport();
      endAs(report, 0, state);
      failedFinding(report);
    }
  );

  test('a child action or a span that fails fails its sample', () => {
    const child: WorkSpec[] = commitWork(500).slice(3, 4);
    const withChild = () =>
      generateReport({ cases: [{ case: 'grid.commit', work: commitWork(500), child }] });
    const failedChild = withChild();
    const childId = failedChild.actions.find((a) => a.parent !== null)!.id;
    endAs(failedChild, childId, 'failed');
    failedFinding(failedChild);
    const failedSpan = generateReport();
    const close = failedSpan.lifecycle.find((l) => l.span !== null && l.state === 'completed')!;
    close.state = 'failed';
    failedFinding(failedSpan);
  });

  test('a refusal is a checked result, so a refused root passes', () => {
    const report = generateReport({
      cases: [{ case: 'grid.commit', work: commitWork(500), end: () => 'refused' }],
    });
    const result = review(report, [cellsLimit()]);
    expect([result.cases, result.failed]).toEqual([[], false]);
  });
});

describe('sample minima', () => {
  const p95 = (samples: number) =>
    only(review(generateReport({ samples }), [cellsLimit({ statistic: 'p95' })]).decisions);
  const p99 = (samples: number) =>
    only(review(generateReport({ samples }), [cellsLimit({ statistic: 'p99' })]).decisions);

  test('p95 needs 20 samples and p99 needs 100', () => {
    expect(MIN_SAMPLES).toEqual({ max: 1, total: 1, p95: 20, p99: 100 });
    expect([p95(19).outcome, p95(19).reason]).toEqual(['unavailable', 'insufficient-samples']);
    expect(p95(20).outcome).toBe('pass');
    expect(p99(99).reason).toBe('insufficient-samples');
    expect(p99(100).outcome).toBe('pass');
  });

  test('the p95 of 20 samples is the 19th lowest, so one outlier does not move it', () => {
    const work = commitWork(500).map((unit) =>
      unit.counter === 'cells'
        ? { ...unit, count: (i: number) => (i === 0 ? 99_999 : 10_000) }
        : unit
    );
    const pass = only(
      review(generateReport({ samples: 20, cases: [{ case: 'grid.commit', work }] }), [
        cellsLimit({ statistic: 'p95' }),
      ]).decisions
    );
    expect([pass.actual, pass.outcome]).toEqual([10_000, 'pass']);
    const caught = only(
      review(generateReport({ samples: 20, cases: [{ case: 'grid.commit', work }] }), [
        cellsLimit(),
      ]).decisions
    );
    expect([caught.actual, caught.outcome]).toEqual([99_999, 'fail']);
  });
});

describe('callers', () => {
  test('work of a child action counts for its root and names its caller', () => {
    const child: WorkSpec[] = [
      {
        phase: 'index',
        owner: 'store',
        caller: 'store.deferred-facts',
        read: 'store.sheet-index',
        counter: 'cells',
        unit: 'cell',
        count: (i) => (i === 0 ? 5 : 0),
      },
    ];
    const report = generateReport({
      cases: [{ case: 'grid.commit', work: commitWork(500), child }],
    });
    const decision = only(review(report, [cellsLimit()]).decisions);
    expect([decision.actual, decision.outcome]).toEqual([10_005, 'fail']);
    expect(decision.callers).toEqual(['store.transact', 'store.deferred-facts']);
  });

  test('work from a caller that the case does not list is inconsistent', () => {
    // Every caller identity changed.
    const renamed = generateReport();
    for (const record of renamed.work) record.caller = 'store.other';
    // One unlisted caller, on every record of the span of one cells record: a span has one caller.
    const moveSpan = (report: Report): void => {
      const span = report.work.find((record) => record.counter === 'cells')!.span;
      for (const record of report.work) if (record.span === span) record.caller = 'layout.window';
    };
    const one = generateReport();
    moveSpan(one);
    // The same work, listed by the case: a positive control.
    const listed = generateReport();
    moveSpan(listed);
    listed.cases[0]!.callers.push('layout.window');
    for (const report of [renamed, one]) {
      const result = review(report, [cellsLimit()]);
      expect(result.inconsistencies).toEqual(['unknown-caller']);
      expect(only(result.decisions).reason).toBe('inconsistent-total');
      expect(result.failed).toBe(true);
    }
    expect(review(listed, [cellsLimit()]).inconsistencies).toEqual([]);
  });

  test('the cap never hides the caller of the peak record', () => {
    const work: WorkSpec[] = [];
    for (let c = 0; c < 69; c += 1)
      for (let r = 0; r < 10; r += 1)
        work.push({
          phase: 'index',
          owner: 'store',
          caller: `store.caller-${String(c).padStart(2, '0')}`,
          read: null,
          counter: 'cells',
          unit: 'cell',
          count: () => 10,
        });
    work.push({
      phase: 'index',
      owner: 'store',
      caller: 'store.peak',
      read: null,
      counter: 'cells',
      unit: 'cell',
      count: () => 99,
    });
    const report = generateReport({ samples: 1, cases: [{ case: 'grid.commit', work }] });
    // The case lists 64 of its 70 callers: a full list can be a cut list.
    expect(report.cases[0]!.callers).toHaveLength(64);
    expect(report.cases[0]!.callers).not.toContain('store.peak');
    const result = review(report, [cellsLimit({ limit: 100_000, target: null })]);
    expect(result.inconsistencies).toEqual([]);
    const decision = only(result.decisions);
    expect(decision.callers).toHaveLength(64);
    expect(decision.callers).toContain('store.peak');
    expect(decision.callers[0]).toBe('store.caller-00');
    expect(result.omittedCallers).toEqual([6]);
  });
});

describe('forged and inconsistent reports', () => {
  test('imported decisions are ignored: the events decide', () => {
    const report = generateReport({ rows: 2000 });
    report.decisions = [
      {
        case: 'grid.commit',
        seed: 7,
        phase: 'index',
        owner: 'store',
        callers: [],
        counter: 'cells',
        unit: 'cell',
        actual: 1,
        target: null,
        limit: 10_000,
        bound: 'max',
        baseline: 'unavailable',
        delta: null,
        outcome: 'pass',
        reason: null,
        reproduce: [],
      },
    ];
    const decision = only(review(report, [cellsLimit()]).decisions);
    expect([decision.actual, decision.outcome]).toEqual([40_000, 'fail']);
  });

  const inconsistent = (mutate: (report: Report) => void) => {
    const report = generateReport();
    mutate(report);
    return review(report, [cellsLimit()]);
  };

  test('a report that fails only the arithmetic check fails the review with its errors', () => {
    const report = generateReport();
    // An end time that differs from its lifecycle record: no check of `measure.ts` reads it.
    report.actions[0]!.end! += 0.5;
    const result = review(report, [cellsLimit()]);
    expect(result.valid).toBe(true);
    expect(result.inconsistencies).toEqual(['reconcile']);
    expect(result.errors).toEqual(['actions[0]: its end differs from its end record']);
    expect(only(result.decisions).reason).toBe('inconsistent-total');
    expect(result.failed).toBe(true);
  });

  test('a lifecycle record turned back to started is refused', () => {
    const report = generateReport();
    report.lifecycle[report.lifecycle.length - 1]!.state = 'started';
    expect(checkReport(report).ok).toBe(false);
    const result = review(report, [cellsLimit()]);
    expect(result.inconsistencies).toContain('reconcile');
    expect(result.failed).toBe(true);
  });

  test.each([
    ['cache-builds', (r: Report): void => void (r.caches[0]!.builds = 4)],
    ['work-sequence', (r: Report): void => void (r.work[1]!.seq = r.work[0]!.seq)],
    ['complete-with-loss', (r: Report): void => void (r.loss = { events: 1, bytes: 0 })],
    ['duplicate-action', (r: Report): void => void (r.actions[1]!.id = r.actions[0]!.id)],
    [
      'parent-cycle',
      (r: Report): void => {
        r.actions[0]!.parent = 1;
        r.actions[1]!.parent = 0;
      },
    ],
    ['unknown-parent', (r: Report): void => void (r.actions[0]!.parent = 42)],
    [
      'unit-conflict',
      (r: Report): void => {
        const record = r.work.find((w) => w.counter === 'rows-cached')!;
        record.unit = 'cell';
      },
    ],
  ] as const)('%s fails the review whatever the counts say', (code, mutate) => {
    const result = inconsistent(mutate);
    expect(result.inconsistencies).toContain(code);
    expect(result.failed).toBe(true);
    const decision = only(result.decisions);
    expect([decision.outcome, decision.reason, decision.actual]).toEqual([
      'fail',
      'inconsistent-total',
      null,
    ]);
  });

  test('counts that add past the safe range fail as an overflow', () => {
    const huge = withCounter(commitWork(500), 'cells', { count: () => Number.MAX_SAFE_INTEGER });
    const work = [...huge, huge.find((unit) => unit.counter === 'cells')!];
    const report = generateReport({ samples: 1, cases: [{ case: 'grid.commit', work }] });
    const decision = only(review(report, [cellsLimit()]).decisions);
    expect([decision.outcome, decision.reason]).toEqual(['fail', 'inconsistent-total']);
  });
});

describe('case results come before counts', () => {
  test('an incorrect result accepts no count and fails the review', () => {
    const report = generateReport();
    report.cases[0]!.actual = 'refused';
    const result = review(report, [cellsLimit()]);
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'incorrect-result' }]);
    expect([result.decisions[0]!.actual, result.decisions[0]!.outcome]).toEqual([
      null,
      'unavailable',
    ]);
    expect(result.failed).toBe(true);
  });

  test('an incomplete case and a missing case fail the review', () => {
    const report = generateReport();
    report.cases[0]!.complete = false;
    expect(review(report, [cellsLimit()]).cases).toEqual([
      { case: 'grid.commit', reason: 'incomplete-case' },
    ]);
    const missing = review(generateReport(), [cellsLimit({ case: 'grid.paste' })]);
    expect(missing.cases).toEqual([{ case: 'grid.paste', reason: 'missing-case' }]);
    expect(missing.decisions[0]!.reason).toBe('missing-counter');
    expect(missing.failed).toBe(true);
  });
});

describe('untrusted input and output fields', () => {
  test('an unknown field refuses the report and the error never echoes it', () => {
    const report = generateReport() as unknown as Record<string, unknown>;
    (report.run as Record<string, unknown>).secretPath = '/home/user/private.xlsx';
    const result = review(report, COMMIT_LIMITS);
    expect([result.valid, result.failed]).toEqual([false, true]);
    expect(result.decisions).toEqual([]);
    expect(JSON.stringify(result)).not.toContain('private');
    expect(JSON.stringify(result)).not.toContain('secretPath');
  });

  test('a prototype key and a cell address as a caller are refused', () => {
    const polluted = JSON.parse(
      JSON.stringify(generateReport()).replace('"loss":', '"__proto__":{"complete":true},"loss":')
    );
    expect(review(polluted, COMMIT_LIMITS).valid).toBe(false);
    const report = generateReport();
    report.work[0]!.caller = 'Sheet1!A1';
    const result = review(report, COMMIT_LIMITS);
    expect(result.valid).toBe(false);
    expect(JSON.stringify(result)).not.toContain('Sheet1');
  });

  test('the review holds only approved fields', () => {
    const allowed = new Set([
      ...['version', 'valid', 'errors', 'inconsistencies', 'decisions', 'omittedCallers'],
      ...['cases', 'comparison', 'summary', 'failed', 'pass', 'warn', 'fail', 'unavailable'],
      ...['warnings', 'case', 'seed', 'phase', 'owner', 'callers', 'counter', 'unit', 'actual'],
      ...['target', 'limit', 'bound', 'baseline', 'delta', 'outcome', 'reason', 'reproduce'],
      ...['available', 'entries', 'differences', 'status', 'before', 'after', 'read', 'mode'],
    ]);
    const report = generateReport({ rows: 2000 });
    const keys = new Set<string>();
    const walk = (value: unknown): void => {
      if (Array.isArray(value)) value.forEach(walk);
      else if (value !== null && typeof value === 'object')
        for (const [key, inner] of Object.entries(value)) {
          keys.add(key);
          walk(inner);
        }
    };
    walk(review(report, COMMIT_LIMITS, { base: generateReport() }));
    for (const key of keys) expect(allowed).toContain(key);
  });

  test('a review is deterministic', () => {
    const a = review(generateReport({ rows: 2000 }), COMMIT_LIMITS, { base: generateReport() });
    const b = review(generateReport({ rows: 2000 }), COMMIT_LIMITS, { base: generateReport() });
    expect(JSON.stringify(a)).toBe(JSON.stringify(b));
  });
});

describe('limit definitions', () => {
  test.each([
    ['an empty list', []],
    ['an unknown field', [{ ...cellsLimit(), note: 'x' }]],
    ['a duplicate counter', [cellsLimit(), cellsLimit({ limit: 3 })]],
    ['a target with an exact bound', [cellsLimit({ bound: 'exact' })]],
    ['a target above the limit', [cellsLimit({ target: 10_001 })]],
    ['nothing under zero', [cellsLimit({ bound: 'under', limit: 0, target: null })]],
    ['an unknown phase', [cellsLimit({ phase: 'later' as never })]],
    ['a negative limit', [cellsLimit({ limit: -1, target: null })]],
    ['an infinite limit', [cellsLimit({ limit: Number.POSITIVE_INFINITY })]],
    ['a counter outside the identifier pattern', [cellsLimit({ counter: 'Cells Indexed' })]],
  ] as const)('refuses %s', (_name, limits) => {
    expect(() => defineLimits(limits as readonly WorkLimit[])).toThrow();
    expect(() => review(generateReport(), limits as readonly WorkLimit[])).toThrow();
  });
});
