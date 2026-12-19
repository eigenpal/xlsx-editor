// The comparison base of the work command (`work.ts`) on real collected reports. A base is
// untrusted: a base case whose check ID, callers or terminal action state differ from the trusted
// case definition compares as a changed input, never as an improvement. A base of another mode, a
// partial base and a base with other cases still compare the cases they share. The absolute
// checks of the head never depend on the base.

import { beforeAll, describe, expect, test } from 'bun:test';

import type { ActionReport } from '../action/schema.ts';
import type { Mutable } from '../action-report/report-kit.ts';
import { catalog } from './catalog.ts';
import { collect } from './record.ts';
import { assess, changedBaseCases } from './work.ts';

type Report = Mutable<ActionReport>;

const all = catalog('grid.500');
const pick = (...ids: string[]) => all.filter((row) => ids.includes(row.id));
const rows = pick('grid.commit', 'grid.select');
const config = {
  revision: 'worktree',
  seed: 7,
  samples: 2,
  warmup: 0,
  fixture: 'grid.500',
};

let head: ActionReport;
let traced: ActionReport;
let partial: ActionReport;

beforeAll(async () => {
  [head, traced, partial] = await Promise.all([
    collect({ ...config, cases: rows, instrumentation: 'counters' }),
    collect({ ...config, cases: rows, instrumentation: 'events' }),
    collect({ ...config, cases: pick('grid.commit'), instrumentation: 'counters' }),
  ]);
});

const copy = (report: ActionReport): Report => structuredClone(report) as Report;

/** The cells-indexed records of grid.commit in `report`. */
const indexed = (report: Report) => {
  const roots = new Set(report.actions.filter((a) => a.kind === 'grid.commit').map((a) => a.id));
  return report.work.filter((w) => roots.has(w.action) && w.counter === 'cells-indexed');
};

/** A base whose grid.commit indexes 10 more cells in each sample. */
const larger = (mutate: (r: Report) => void = () => {}): Report => {
  const base = copy(head);
  for (const record of indexed(base)) record.count += 10;
  mutate(base);
  return base;
};

const statuses = (result: ReturnType<typeof assess>, caseId: string) =>
  [
    ...new Set(
      result.review
        .comparison!.entries.filter((e) => e.case === caseId)
        .map((e) => `${e.status} ${e.reason ?? ''}`.trim())
    ),
  ].sort();

const cellEntry = (result: ReturnType<typeof assess>) =>
  result.review.comparison!.entries.find(
    (e) => e.case === 'grid.commit' && e.counter === 'cells-indexed'
  )!;

describe('comparison base identity', () => {
  test('control: the same identity with more base work is an improvement', () => {
    const result = assess(head, rows, larger());
    expect(result.failed).toBe(false);
    expect([cellEntry(result).status, cellEntry(result).delta]).toEqual(['improved', -10]);
    expect(changedBaseCases(larger(), rows)).toEqual([]);
    expect(statuses(assess(head, rows, head), 'grid.select')).toEqual(['stable']);
  });

  test.each([
    [
      'a changed check ID',
      (r: Report): void => {
        r.cases[0]!.checks = ['grid.commit.other'];
      },
    ],
    [
      'a refused commit',
      (r: Report) => {
        const root = r.actions.filter((a) => a.kind === 'grid.commit').at(-1)!;
        root.state = 'refused';
        for (const record of r.lifecycle)
          if (record.action === root.id && record.span === null && record.state === 'completed')
            record.state = 'refused';
      },
    ],
    [
      'work of another caller',
      (r: Report) => {
        // Every record of a span carries the caller of the span.
        const spans = new Set(indexed(r).map((w) => w.span));
        for (const record of r.work) if (spans.has(record.span)) record.caller = 'other.caller';
        r.cases[0]!.callers = [...r.cases[0]!.callers, 'other.caller'];
      },
    ],
  ] as const)('%s in the base is a changed input, never an improvement', (_name, mutate) => {
    expect(head.cases[0]!.case).toBe('grid.commit');
    const base = larger(mutate);
    expect(changedBaseCases(base, rows)).toEqual(['grid.commit']);
    const result = assess(head, rows, base);
    expect(statuses(result, 'grid.commit')).toEqual(['unavailable changed-input']);
    expect(result.review.comparison!.differences).toEqual([]);
    expect(result.diagnostics).toContain('grid.commit comparison base does not match the case.');
    // The other case still compares, and the absolute checks of the head still pass.
    expect(statuses(result, 'grid.select')).toEqual(['stable']);
    expect(result.failed).toBe(false);
  });

  test('a base of another instrumentation mode compares nothing', () => {
    expect(changedBaseCases(traced, rows)).toEqual([]);
    const result = assess(head, rows, traced);
    for (const id of ['grid.commit', 'grid.select'])
      expect(statuses(result, id)).toEqual(['unavailable changed-input']);
    expect(result.failed).toBe(false);
  });

  test.each(['cancelled', 'superseded', 'refused', 'transferred', 'published'] as const)(
    'a %s span cannot prove a completed measurement on either side',
    (state) => {
      for (const clean of [head, traced]) {
        const report = copy(clean);
        const item = indexed(report)[0]!;
        report.lifecycle.find((l) => l.span === item.span && l.state === 'completed')!.state =
          state;
        expect(assess(report, rows).failed).toBe(true);
        for (const counter of indexed(report)) counter.count += 10;
        const result = assess(clean, rows, report);
        expect(statuses(result, 'grid.commit')).toEqual(['unavailable changed-input']);
        expect(statuses(result, 'grid.select')).toEqual(['stable']);
        expect(result.review.comparison!.differences).toEqual([]);
        expect(result.review.comparison!.available).toBe(true);
      }
    }
  );

  test('if every measured span was cancelled there is no comparison', () => {
    const cancelled = copy(traced);
    for (const record of cancelled.lifecycle)
      if (record.span !== null && record.state === 'completed') record.state = 'cancelled';
    const result = assess(traced, rows, cancelled);
    expect(result.review.comparison).toMatchObject({
      available: false,
      reason: 'changed-input',
      differences: [],
    });
  });

  test('a partial base compares its cases, and a new case has no baseline', () => {
    const result = assess(head, rows, partial);
    expect(statuses(result, 'grid.commit')).toEqual(['stable']);
    expect(statuses(result, 'grid.select')).toEqual(['unavailable missing-baseline']);
    expect(result.failed).toBe(false);
    // A base with more cases than the head selects is no changed input either.
    const narrow = pick('grid.commit');
    expect(changedBaseCases(head, narrow)).toEqual([]);
    expect(statuses(assess(partial, narrow, head), 'grid.commit')).toEqual(['stable']);
  });

  test('a child action under a base root is a changed input', () => {
    const base = larger((r) => {
      const root = r.actions.find((a) => a.kind === 'grid.commit')!;
      const child = r.actions.find((a) => a.kind === 'grid.select')!;
      child.parent = root.id;
    });
    expect(changedBaseCases(base, rows)).toContain('grid.commit');
  });

  test('an unavailable comparison never hides an absolute failure of the head', () => {
    const broken = copy(head);
    broken.cases[0]!.actual = null;
    broken.cases[0]!.complete = false;
    const base = larger((r) => void (r.cases[0]!.checks = ['grid.commit.other']));
    const result = assess(broken, rows, base);
    expect(statuses(result, 'grid.commit')).toEqual(['unavailable changed-input']);
    expect(result.failed).toBe(true);
    expect(result.diagnostics).toContain('grid.commit incorrect-result');
  });
});
