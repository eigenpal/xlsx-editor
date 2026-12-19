// The identity of a compared case (`compare.ts`): a base whose check IDs, end states, callers or
// per-sample modes differ from the head is another input, never an improvement. Each generated
// base does more work than the head, so a missing identity check shows as a false improvement.
// Each test keeps a negative control: the same identity with less work is still `improved`, and
// an absolute failure of the head still fails the review.

import { describe, expect, test } from 'bun:test';

import type { ActionReport } from '../action/schema.ts';
import type { WorkLimit } from './limits.ts';
import {
  commitWork,
  generateReport,
  withCounter,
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

/** A commit report whose `cells` record is patched, with optional root end states. */
const commit = (
  patch: Partial<WorkSpec> = {},
  end?: (i: number) => 'completed' | 'refused'
): Report =>
  generateReport({
    cases: [
      {
        case: 'grid.commit',
        work: withCounter(commitWork(500), 'cells', patch),
        ...(end === undefined ? {} : { end }),
      },
    ],
  });

/** The base does 10 more cells in each sample than the head. */
const larger = (patch: Partial<WorkSpec> = {}, end?: (i: number) => 'completed' | 'refused') =>
  commit({ count: () => 10_010, ...patch }, end);

const only = (result: ReturnType<typeof review>) => {
  const entries = result.comparison!.entries;
  expect(entries).toHaveLength(1);
  return entries[0]!;
};

/** The entry is a changed input with no delta. */
const unavailable = (result: ReturnType<typeof review>): void => {
  const entry = only(result);
  expect([entry.status, entry.reason, entry.delta]).toEqual(['unavailable', 'changed-input', null]);
  expect(result.decisions[0]!.baseline).toBe('unavailable');
};

/** The case is another input: no entry compares and no work difference is claimed. */
const changed = (result: ReturnType<typeof review>): void => {
  unavailable(result);
  expect(result.comparison!.differences).toEqual([]);
};

describe('case identity', () => {
  test('control: the same identity with more base work is an improvement', () => {
    const entry = only(review(generateReport(), [cells()], { base: larger() }));
    expect([entry.status, entry.delta]).toEqual(['improved', -10]);
  });

  test('a changed check ID is a changed input', () => {
    const base = larger();
    base.cases[0]!.checks = ['grid.commit.other'];
    changed(review(generateReport(), [cells()], { base }));
    // Another order of the same checks is the same input.
    const twice = (r: Report): Report => ((r.cases[0]!.checks = ['b.result', 'a.result']), r);
    const head = twice(generateReport());
    const reordered = larger();
    reordered.cases[0]!.checks = ['a.result', 'b.result'];
    expect(only(review(head, [cells()], { base: reordered })).status).toBe('improved');
  });

  test('a refused base commit is another input than a completed head commit', () => {
    changed(review(generateReport(), [cells()], { base: larger({}, () => 'refused') }));
    // One refused sample is enough.
    changed(
      review(generateReport(), [cells()], {
        base: larger({}, (i) => (i === 1 ? 'refused' : 'completed')),
      })
    );
    // Refused on both sides is the same input.
    const entry = only(
      review(
        commit({}, () => 'refused'),
        [cells()],
        { base: larger({}, () => 'refused') }
      )
    );
    expect(entry.status).toBe('improved');
  });

  test('work moved to another caller is another metric', () => {
    // The base lists the other caller too, so the report itself is consistent. The first
    // difference names both callers of the moved work.
    const moved = review(generateReport(), [cells()], {
      base: larger({ caller: 'store.problem-scan' }),
    });
    unavailable(moved);
    expect(moved.comparison!.differences.map((d) => d.callers)).toEqual([
      ['store.problem-scan', 'store.transact'],
    ]);
    // A head that adds a caller shows growth only.
    const added = generateReport({
      cases: [
        {
          case: 'grid.commit',
          work: [
            ...withCounter(commitWork(500), 'cells', { count: () => 9_990 }),
            { ...commitWork(500)[2]!, caller: 'store.problem-scan', read: null, count: () => 15 },
          ],
        },
      ],
    });
    expect(only(review(added, [cells()], { base: generateReport() })).status).toBe('worsened');
    const shrunk = generateReport({
      cases: [
        {
          case: 'grid.commit',
          work: [
            ...withCounter(commitWork(500), 'cells', { count: () => 9_980 }),
            { ...commitWork(500)[2]!, caller: 'store.problem-scan', read: null, count: () => 15 },
          ],
        },
      ],
    });
    unavailable(review(shrunk, [cells()], { base: generateReport() }));
  });

  test('modes that move between samples are another input', () => {
    // Over all samples each side measures both modes, so only a per-sample check sees the move.
    const alternate = (draftWhen: (i: number) => boolean, count: number): Report =>
      generateReport({
        cases: [
          {
            case: 'grid.commit',
            work: [
              ...withCounter(commitWork(500), 'cells', {
                count: (i) => (draftWhen(i) ? null : count),
              }),
              {
                ...commitWork(500)[2]!,
                mode: 'draft',
                count: (i) => (draftWhen(i) ? count : null),
              },
            ],
          },
        ],
      });
    const head = alternate((i) => i === 0, 10_000);
    unavailable(review(head, [cells()], { base: alternate((i) => i === 1, 10_010) }));
    // The same modes in the same samples compare.
    expect(only(review(head, [cells()], { base: alternate((i) => i === 0, 10_010) })).status).toBe(
      'improved'
    );
  });

  test('a base with a short sample under an exact pin is no baseline', () => {
    const pin = cells({ bound: 'exact', limit: 10_000 });
    const short = commit({ count: (i) => (i === 1 ? 0 : 10_000) });
    const entry = only(review(generateReport(), [pin], { base: short }));
    expect([entry.status, entry.reason]).toEqual(['unavailable', 'missing-baseline']);
    expect(only(review(generateReport(), [pin], { base: generateReport() })).status).toBe('stable');
  });

  test('a case that the runner refused compares as a changed input', () => {
    changed(review(generateReport(), [cells()], { base: larger(), changedCases: ['grid.commit'] }));
    // Another case name changes nothing.
    expect(
      only(review(generateReport(), [cells()], { base: larger(), changedCases: ['grid.scroll'] }))
        .status
    ).toBe('improved');
  });

  test('an unavailable comparison never hides an absolute failure of the head', () => {
    const base = larger();
    base.cases[0]!.checks = ['grid.commit.other'];
    const result = review(generateReport(), [cells({ limit: 5_000 })], { base });
    changed(result);
    expect([result.decisions[0]!.outcome, result.failed]).toEqual(['fail', true]);
  });
});
