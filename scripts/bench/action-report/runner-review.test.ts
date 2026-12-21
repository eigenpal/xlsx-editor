// The work review (`review.ts`) on a report of the real runner (`../action-runner/record.ts`):
// the 500-row numerical commit, two samples, with the trusted pins of `../action-runner/catalog.ts`.
// A valid report passes. Each independent corruption of the same report must fail the review,
// also when `checkReport` accepts it, and a comparison must never claim an improvement from
// another read or mode.

import { beforeAll, describe, expect, test } from 'bun:test';

import { checkReport } from '../action/reconcile.ts';
import type { ActionReport } from '../action/schema.ts';
import { catalog, limits } from '../action-runner/catalog.ts';
import { options } from '../action-runner/options.ts';
import { collect } from '../action-runner/record.ts';
import type { Mutable } from './report-kit.ts';
import { review } from './review.ts';

type Report = Mutable<ActionReport>;

const rows = catalog('grid.500').filter((row) => row.id === 'grid.commit');
const pins = limits(rows);
let original = '';
const fresh = (): Report => JSON.parse(original) as Report;
const cellsRecords = (report: Report) =>
  report.work.filter(
    (record) => record.read === 'store.sheet-index' && record.counter === 'cells-indexed'
  );
/** The rows that each commit indexes again: the commit derives its index (`row-delta.ts`). */
const reindexedRecords = (report: Report) =>
  report.work.filter(
    (record) =>
      record.read === 'store.sheet-index-delta' && record.counter === 'sheet-index-rows-reindexed'
  );

beforeAll(async () => {
  const report = await collect({
    fixture: 'grid.500',
    samples: 2,
    warmup: 0,
    seed: 7,
    instrumentation: 'counters',
    revision: 'worktree',
    cases: rows,
  });
  original = JSON.stringify(report);
}, 120_000);

describe('a report of the real runner', () => {
  test('passes the review with a reproduction that the command accepts', () => {
    const report = fresh();
    expect(checkReport(report).ok).toBe(true);
    const result = review(report, pins);
    expect(result.inconsistencies).toEqual([]);
    expect(result.cases).toEqual([]);
    expect(result.failed).toBe(false);
    const tokens = result.decisions[0]!.reproduce;
    expect(tokens.slice(0, 3)).toEqual(['--work', '--case', 'grid.commit']);
    expect(options(tokens).cases.map((row) => row.id)).toEqual(['grid.commit']);
  });

  test('two samples with one index observation each', () => {
    expect(fresh().actions.filter((action) => action.parent === null)).toHaveLength(2);
    expect(cellsRecords(fresh())).toHaveLength(2);
    expect(reindexedRecords(fresh()).map((record) => record.count)).toEqual([1, 1]);
  });
});

describe('each corruption fails the review', () => {
  const fails = (mutate: (report: Report) => void) => {
    const report = fresh();
    mutate(report);
    const result = review(report, pins);
    expect(result.failed).toBe(true);
    expect(result.decisions.some((decision) => decision.outcome === 'pass')).toBe(
      result.inconsistencies.length === 0 && result.cases.length === 0
    );
    return result;
  };

  test('both terminal records of sample 2 set to failed', () => {
    const result = fails((report) => {
      const root = report.actions.filter((action) => action.parent === null)[1]!;
      root.state = 'failed';
      report.lifecycle.find(
        (l) => l.action === root.id && l.span === null && l.state !== 'started'
      )!.state = 'failed';
    });
    expect(result.cases).toEqual([{ case: 'grid.commit', reason: 'failed-action' }]);
  });

  test('the second root kind set to another kind', () => {
    const result = fails((report) => {
      report.actions.filter((action) => action.parent === null)[1]!.kind = 'unknown.y';
    });
    expect(result.inconsistencies).toContain('sample-count');
  });

  test('the declared samples set to one', () => {
    const result = fails((report) => void (report.run.samples = 1));
    expect(result.inconsistencies).toContain('sample-count');
  });

  test('every caller identity changed', () => {
    const result = fails((report) => {
      for (const record of report.work) record.caller = 'store.other';
    });
    expect(result.inconsistencies).toContain('unknown-caller');
  });

  test('one index observation set to zero', () => {
    const result = fails((report) => void (reindexedRecords(report)[1]!.count = 0));
    const rows = result.decisions.find((d) => d.counter === 'sheet-index-rows-reindexed')!;
    expect([rows.actual, rows.outcome, rows.reason]).toEqual([0, 'fail', 'under-limit']);
  });

  test('the last lifecycle record turned back to started', () => {
    const result = fails((report) => {
      report.lifecycle[report.lifecycle.length - 1]!.state = 'started';
    });
    expect(result.inconsistencies).toContain('reconcile');
  });
});

describe('a comparison with the real report', () => {
  test('a base index count in another read and mode is never an improvement', () => {
    const base = fresh();
    // A span has one mode, so every record of the moved spans changes mode.
    const spans = new Set(cellsRecords(base).map((record) => record.span));
    for (const record of base.work) if (spans.has(record.span)) record.mode = 'draft';
    for (const record of cellsRecords(base)) {
      record.read = 'layout.window';
      record.count += 10;
    }
    const result = review(fresh(), pins, { base });
    const entry = result.comparison!.entries.find((e) => e.counter === 'cells-indexed')!;
    expect([entry.status, entry.reason]).toEqual(['unavailable', 'changed-input']);
    expect(result.comparison!.entries.some((e) => e.status === 'improved')).toBe(false);
  });

  test('a base with a wrong result shows no first difference', () => {
    const base = fresh();
    base.cases[0]!.actual = 'wrong';
    for (const record of cellsRecords(base)) record.count *= 4;
    const result = review(fresh(), pins, { base });
    expect(result.comparison!.differences).toEqual([]);
    expect(result.failed).toBe(false);
  });
});
