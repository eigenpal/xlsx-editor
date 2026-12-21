// The advisory comparison of the work review (`compare.ts`, through `review.ts`) on generated
// base and head reports (`report-kit.ts`). Each generated report comes from the real collector
// and passes `checkReport`. Each status has a positive case and a negative control. A comparison
// never changes an absolute verdict.

import { describe, expect, test } from 'bun:test';

import type { ActionReport } from '../action/schema.ts';
import type { WorkLimit } from './limits.ts';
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

const cells = (patch: Partial<WorkLimit> = {}): WorkLimit => ({
  case: 'grid.commit',
  phase: 'index',
  owner: 'store',
  counter: 'cells',
  unit: 'cell',
  statistic: 'max',
  bound: 'max',
  limit: 20_000,
  target: null,
  ...patch,
});

/** One more `cells` record in each sample, from `caller`. */
const extraCells = (extra: number, caller: string): WorkSpec => ({
  phase: 'index',
  owner: 'store',
  caller,
  read: caller === 'store.transact' ? 'store.sheet-index' : null,
  counter: 'cells',
  unit: 'cell',
  count: () => extra,
});

/** A head whose commit indexes `extra` more cells in each sample, from `caller`. */
function grown(extra: number, caller = 'store.transact', rows = 500) {
  const work = [...commitWork(rows), extraCells(extra, caller)];
  return generateReport({ rows, cases: [{ case: 'grid.commit', work }] });
}

/** A report whose commit runs `work`. */
const commitOf = (work: readonly WorkSpec[], samples?: number): Report =>
  generateReport({
    ...(samples === undefined ? {} : { samples }),
    cases: [{ case: 'grid.commit', work }],
  });

const entryOf = (result: ReturnType<typeof review>) => {
  expect(result.comparison).not.toBeNull();
  expect(result.comparison!.entries).toHaveLength(1);
  return result.comparison!.entries[0]!;
};

describe('matching inputs', () => {
  test('more work is worsened, names the growing caller, and fills the decision delta', () => {
    const result = review(grown(20, 'store.problem-scan'), [cells()], { base: generateReport() });
    const entry = entryOf(result);
    expect([entry.status, entry.before, entry.after, entry.delta]).toEqual([
      'worsened',
      10_000,
      10_020,
      20,
    ]);
    expect(entry.callers).toEqual(['store.problem-scan', 'store.transact']);
    expect([result.decisions[0]!.baseline, result.decisions[0]!.delta]).toEqual(['available', 20]);
    expect(result.decisions[0]!.outcome).toBe('pass');
    expect(result.summary.warnings).toBe(1);
    expect(result.failed).toBe(false);
  });

  test('crossing the target is a new warning; staying over it is worsened', () => {
    const limit = cells({ target: 10_000 });
    expect(entryOf(review(grown(10), [limit], { base: generateReport() })).status).toBe(
      'new-warning'
    );
    expect(entryOf(review(grown(20), [limit], { base: grown(10) })).status).toBe('worsened');
  });

  test('less work is improved and the same work is stable', () => {
    const improved = entryOf(review(generateReport(), [cells()], { base: grown(20) }));
    expect([improved.status, improved.delta]).toEqual(['improved', -20]);
    const stable = entryOf(review(generateReport(), [cells()], { base: generateReport() }));
    expect([stable.status, stable.delta]).toEqual(['stable', 0]);
  });

  test('a comparison never changes an absolute verdict', () => {
    const result = review(generateReport({ rows: 2000 }), [cells()], {
      base: generateReport({ rows: 2000 }),
    });
    expect(entryOf(result).status).toBe('stable');
    expect([result.decisions[0]!.outcome, result.failed]).toEqual(['fail', true]);
  });
});

describe('unavailable comparisons', () => {
  test('a changed fixture that looks faster is never an improvement', () => {
    const base = grown(500);
    base.run.fixture.digest = 'b'.repeat(64);
    const result = review(generateReport(), [cells()], { base });
    const entry = entryOf(result);
    expect([entry.status, entry.reason, entry.delta]).toEqual([
      'unavailable',
      'changed-input',
      null,
    ]);
    expect(result.comparison!.available).toBe(false);
    expect(result.decisions[0]!.baseline).toBe('unavailable');
  });

  test.each([
    ['an unknown digest', (r: Report): void => void (r.run.fixture.digest = null)],
    ['another seed', (r: Report): void => void (r.run.seed = 8)],
    ['another profile', (r: Report): void => void (r.run.profile = 'chromium')],
    ['another viewport', (r: Report): void => void (r.run.viewport = null)],
    ['another capability', (r: Report): void => void (r.run.capabilities = ['pivots'])],
    ['another sample count', (r: Report): void => void (r.run.warmup = 2)],
  ] as const)('%s on the base is a changed input', (_name, mutate) => {
    const base = generateReport();
    mutate(base);
    expect(entryOf(review(generateReport(), [cells()], { base })).reason).toBe('changed-input');
  });

  test('two unknown digests never match', () => {
    const base = generateReport({ digest: null });
    const head = generateReport({ digest: null });
    expect(entryOf(review(head, [cells()], { base })).reason).toBe('changed-input');
  });

  test('another case variant or route is a changed input', () => {
    const variant = generateReport();
    variant.cases[0]!.variant = 'wrapped';
    expect(entryOf(review(generateReport(), [cells()], { base: variant })).reason).toBe(
      'changed-input'
    );
    const route = generateReport();
    route.cases[0]!.route = 'grid.commit.tab';
    expect(entryOf(review(generateReport(), [cells()], { base: route })).reason).toBe(
      'changed-input'
    );
  });

  test('a base without the counter is missing its baseline, and the absolute limit still applies', () => {
    const base = generateReport({
      rows: 2000,
      cases: [{ case: 'grid.commit', work: withoutCounter(commitWork(2000), 'cells') }],
    });
    const result = review(generateReport({ rows: 2000 }), [cells({ limit: 10_000 })], { base });
    expect([entryOf(result).status, entryOf(result).reason]).toEqual([
      'unavailable',
      'missing-baseline',
    ]);
    expect([result.decisions[0]!.outcome, result.failed]).toEqual(['fail', true]);
  });

  test('a failed, refused or inconsistent base gives no comparison', () => {
    expect(entryOf(review(generateReport(), [cells()], { base: null })).reason).toBe(
      'missing-baseline'
    );
    const refused = { ...generateReport(), extra: 1 };
    expect(entryOf(review(generateReport(), [cells()], { base: refused })).reason).toBe(
      'missing-baseline'
    );
    const forged = grown(500);
    forged.caches[0]!.builds = 0;
    expect(entryOf(review(generateReport(), [cells()], { base: forged })).reason).toBe(
      'inconsistent-total'
    );
    const wrong = generateReport();
    wrong.cases[0]!.actual = 'refused';
    expect(entryOf(review(generateReport(), [cells()], { base: wrong })).reason).toBe(
      'missing-baseline'
    );
  });

  test('a base that lost records is no baseline', () => {
    const base = generateReport();
    base.loss = { events: 2, bytes: 0 };
    base.complete = false;
    base.gaps = ['lost-event'];
    expect(entryOf(review(generateReport(), [cells()], { base })).reason).toBe('lost-event');
  });

  test('a case removed from the head stays visible as a coverage failure', () => {
    const head = generateReport({
      cases: [{ case: 'grid.scroll', work: commitWork(500) }],
    });
    const result = review(head, [cells()], { base: generateReport() });
    expect([entryOf(result).status, entryOf(result).reason]).toEqual([
      'missing-case',
      'missing-counter',
    ]);
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'missing-case' }]);
    expect(result.failed).toBe(true);
  });

  test('a failed sample in the base is no baseline', () => {
    const base = generateReport({
      cases: [
        {
          case: 'grid.commit',
          work: commitWork(500),
          end: (i) => (i === 2 ? 'failed' : 'completed'),
        },
      ],
    });
    const result = review(generateReport(), [cells()], { base });
    expect([entryOf(result).status, entryOf(result).reason]).toEqual([
      'unavailable',
      'missing-baseline',
    ]);
    expect(result.comparison!.differences).toEqual([]);
  });

  test('a base with another number of samples than it declares is no baseline', () => {
    // Both runs declare two samples, but the base holds three, with more work.
    const base = grown(500);
    base.run.samples = 2;
    const head = generateReport({ samples: 2 });
    const result = review(head, [cells()], { base });
    expect(result.inconsistencies).toEqual([]);
    expect([entryOf(result).status, entryOf(result).reason]).toEqual([
      'unavailable',
      'inconsistent-total',
    ]);
    expect(result.comparison!.differences).toEqual([]);
  });

  test('the same counter of another read or mode is another metric, never an improvement', () => {
    // The base counts its cells in another read and mode, and counts more of them.
    const moved = commitOf(
      withCounter(commitWork(500), 'cells', {
        read: 'layout.window',
        mode: 'draft',
        count: () => 10_010,
      })
    );
    const result = review(generateReport(), [cells()], { base: moved });
    expect([entryOf(result).status, entryOf(result).reason, entryOf(result).delta]).toEqual([
      'unavailable',
      'changed-input',
      null,
    ]);
    expect(result.decisions[0]!.baseline).toBe('unavailable');
    // Each change alone is another metric too, in both directions.
    for (const patch of [{ read: 'layout.window' }, { mode: 'draft' as const }]) {
      const base = commitOf(
        withCounter(commitWork(500), 'cells', { ...patch, count: () => 10_010 })
      );
      expect(entryOf(review(generateReport(), [cells()], { base })).reason).toBe('changed-input');
      const head = commitOf(
        withCounter(commitWork(500), 'cells', { ...patch, count: () => 10_020 })
      );
      expect(entryOf(review(head, [cells()], { base: generateReport() })).reason).toBe(
        'changed-input'
      );
    }
  });

  test('a head that adds a read shows its growth, never an improvement', () => {
    // More work from a new scan outside the read is a real regression.
    expect(
      entryOf(review(grown(20, 'store.problem-scan'), [cells()], { base: generateReport() })).status
    ).toBe('worsened');
    // The read of the base measures less in the head, and a new read adds less than that.
    const shifted = commitOf([
      ...withCounter(commitWork(500), 'cells', { count: () => 9_000 }),
      extraCells(500, 'store.problem-scan'),
    ]);
    expect(entryOf(review(shifted, [cells()], { base: generateReport() })).reason).toBe(
      'changed-input'
    );
  });

  test('a case new in the head has no baseline', () => {
    const base = generateReport({ cases: [{ case: 'grid.scroll', work: commitWork(500) }] });
    expect(entryOf(review(generateReport(), [cells()], { base })).reason).toBe('missing-baseline');
  });

  test('without a base option no comparison runs', () => {
    expect(review(generateReport(), [cells()]).comparison).toBeNull();
  });
});

describe('timing comparisons', () => {
  const frame = (ms: (i: number) => number | null): WorkSpec[] => [
    {
      phase: 'paint',
      owner: 'adapter',
      caller: 'adapter.first-frame',
      read: null,
      counter: 'first-correct-frame',
      unit: 'ms',
      count: ms,
    },
  ];
  const limit: WorkLimit = {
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
  const run = (ms: number, samples = 3) =>
    generateReport({ samples, cases: [{ case: 'grid.type', work: frame(() => ms) }] });

  test('a change within the noise is stable, past it is worsened', () => {
    expect(entryOf(review(run(104), [limit], { base: run(100) })).status).toBe('stable');
    expect(entryOf(review(run(106), [limit], { base: run(100) })).status).toBe('worsened');
    expect(entryOf(review(run(106), [limit], { base: run(100), timingNoisePct: 10 })).status).toBe(
      'stable'
    );
  });

  test('a percentile comparison needs its sample minimum on both sides', () => {
    const p95 = { ...limit, statistic: 'p95' as const };
    // Another sample count is another input; a base that measured 19 of its 20 samples is short.
    expect(entryOf(review(run(100, 20), [p95], { base: run(100, 19) })).reason).toBe(
      'changed-input'
    );
    const short = generateReport({
      samples: 20,
      cases: [{ case: 'grid.type', work: frame((i) => (i === 0 ? null : 100)) }],
    });
    expect(entryOf(review(run(100, 20), [p95], { base: short })).reason).toBe(
      'insufficient-samples'
    );
    expect(entryOf(review(run(100, 20), [p95], { base: run(100, 20) })).status).toBe('stable');
  });

  test('a negative noise percentage is refused', () => {
    expect(() => review(run(100), [limit], { base: run(100), timingNoisePct: -1 })).toThrow();
  });
});

describe('first difference', () => {
  test('a new counter in an earlier phase is the first difference, even without a limit', () => {
    const head = commitOf([
      ...commitWork(500),
      extraCells(20, 'store.transact'),
      {
        phase: 'validate',
        owner: 'store',
        caller: 'store.formula-scan',
        read: null,
        counter: 'formulas',
        unit: 'formula',
        count: () => 3,
      },
    ]);
    const result = review(head, [cells()], { base: generateReport() });
    expect(result.comparison!.differences).toEqual([
      {
        case: 'grid.commit',
        phase: 'validate',
        owner: 'store',
        counter: 'formulas',
        unit: 'formula',
        read: null,
        mode: 'committed',
        before: null,
        after: 9,
        callers: ['store.formula-scan'],
        omittedCallers: 0,
      },
    ]);
  });

  test('a vanished counter is a difference too', () => {
    const head = commitOf(withoutCounter(commitWork(500), 'transactions'));
    const difference = review(head, [cells()], { base: generateReport() }).comparison!
      .differences[0]!;
    expect([difference.phase, difference.counter, difference.before, difference.after]).toEqual([
      'transact',
      'transactions',
      3,
      null,
    ]);
  });

  test('the same total from another caller is a difference: no caller hides behind a sum', () => {
    const cached = commitWork(500).find((unit) => unit.counter === 'rows-cached')!;
    const head = commitOf([
      ...withCounter(commitWork(500), 'rows-cached', { count: (i) => (i === 0 ? null : 499) }),
      { ...cached, caller: 'layout.selection', count: (i) => (i === 0 ? 499 : null) },
    ]);
    const difference = review(head, [cells()], { base: generateReport() }).comparison!
      .differences[0]!;
    expect([difference.counter, difference.before, difference.after]).toEqual([
      'rows-cached',
      1497,
      1497,
    ]);
    // The same change in size: the growing caller first.
    expect(difference.callers).toEqual(['layout.selection', 'layout.row-offsets']);
  });

  test('a first difference keeps the read and the mode of its work', () => {
    const head = commitOf(withCounter(commitWork(500), 'cells', { mode: 'draft' }));
    const differences = review(head, [cells()], { base: generateReport() }).comparison!.differences;
    expect(differences).toHaveLength(1);
    // The same counter in another mode is a vanished key and a new key, never one value.
    expect(differences[0]).toMatchObject({
      phase: 'index',
      counter: 'cells',
      read: 'store.sheet-index',
      mode: 'committed',
      before: 30_000,
      after: null,
    });
    const read = commitOf(withCounter(commitWork(500), 'cells', { read: 'layout.window' }));
    expect(
      review(read, [cells()], { base: generateReport() }).comparison!.differences[0]
    ).toMatchObject({ read: 'layout.window', before: null, after: 30_000 });
  });

  test('a failed, incorrect or incomplete case shows no first difference', () => {
    // A base with a wrong result and other work.
    const wrong = grown(500);
    wrong.cases[0]!.actual = 'wrong';
    const failed = generateReport({
      cases: [
        {
          case: 'grid.commit',
          work: commitWork(500),
          end: (i) => (i === 0 ? 'failed' : 'completed'),
        },
      ],
    });
    const incomplete = grown(500);
    incomplete.cases[0]!.complete = false;
    for (const base of [wrong, failed, incomplete]) {
      const result = review(grown(20), [cells()], { base });
      expect(result.comparison!.differences).toEqual([]);
      expect(entryOf(result).status).toBe('unavailable');
      // The same base against a failed head.
      expect(review(base, [cells()], { base: generateReport() }).comparison!.differences).toEqual(
        []
      );
    }
  });

  test('equal reports have no difference', () => {
    expect(
      review(generateReport(), [cells()], { base: generateReport() }).comparison!.differences
    ).toEqual([]);
  });

  test('no difference is claimed from a lossy side', () => {
    const head = grown(20);
    head.loss = { events: 1, bytes: 0 };
    head.complete = false;
    head.gaps = ['lost-event'];
    expect(review(head, [cells()], { base: generateReport() }).comparison!.differences).toEqual([]);
  });
});
