// The report contract (`schema.ts`), its shape check (`validate.ts`) and its arithmetic check
// (`reconcile.ts`), with the injected faults of diagnostics.md: a lost event, inconsistent totals,
// unsafe fields and a report that claims completeness with a gap. Case `trace.accounting` of the
// work checks.

import { describe, expect, test } from 'bun:test';
import { checkReport, reconcile } from './reconcile.ts';
import {
  ACTION_REPORT_VERSION,
  CASE_ID_PATTERN,
  ID_PATTERN,
  REPORT_LIMITS,
  type ActionReport,
} from './schema.ts';
import { knownReport } from './test-support.ts';
import { validateReport } from './validate.ts';

const clone = (r: ActionReport): Record<string, unknown> => structuredClone(r) as never;

describe('the report contract', () => {
  test('a known record sequence passes both checks, with exact totals', () => {
    const r = knownReport();
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    expect(r.version).toBe(ACTION_REPORT_VERSION);
    expect(r.complete).toBe(true);
    expect(r.caches).toHaveLength(1);
    expect(r.caches[0]).toMatchObject({
      requests: 3,
      hits: 1,
      joins: 1,
      misses: 1,
      missReasons: { cold: 1 },
      builds: 1,
      buildsCompleted: 1,
      visits: 80,
      entries: 1,
      retainedBytes: 400,
    });
    expect(r.work.map((w) => [w.counter, w.count])).toEqual([
      ['builds', 1],
      ['cells', 40],
    ]);
    // One sequence over work, cache and lifecycle, with no gap.
    const seqs = [...r.work, ...r.cache, ...r.lifecycle].map((x) => x.seq).sort((x, y) => x - y);
    expect(seqs).toEqual(seqs.map((_, i) => i));
  });

  test('the identifier patterns refuse paths, spaces, colons and uppercase', () => {
    for (const bad of ['../x', 'a/b', 'Sheet1', 'a b', 'c:\\x', 'a..b', '', 'grid.']) {
      expect(ID_PATTERN.test(bad)).toBe(false);
      expect(CASE_ID_PATTERN.test(bad)).toBe(false);
    }
    expect(ID_PATTERN.test('store.sheet-index')).toBe(true);
    expect(CASE_ID_PATTERN.test('grid')).toBe(false);
    expect(CASE_ID_PATTERN.test('grid.commit')).toBe(true);
  });
});

describe('the shape check refuses unsafe or unbounded fields', () => {
  const refuses = (edit: (r: Record<string, unknown>) => void, rule: RegExp): void => {
    const r = clone(knownReport());
    edit(r);
    const result = validateReport(r);
    expect(result.ok).toBe(false);
    expect(result.errors.join('\n')).toMatch(rule);
    // An error never echoes a refused value.
    expect(result.errors.join('\n')).not.toContain('SECRET');
  };
  const work0 = (r: Record<string, unknown>) => (r.work as Record<string, unknown>[])[0]!;

  test('an unknown field', () => refuses((r) => (work0(r).cellText = 'SECRET'), /unknown field/));
  test('a prototype key', () =>
    refuses(
      (r) => Object.defineProperty(work0(r), '__proto__', { value: 1, enumerable: true }),
      /unknown field/
    ));
  test('a sheet name in a caller', () =>
    refuses((r) => (work0(r).caller = 'SECRET Sheet'), /identifier/));
  test('a path in the fixture', () =>
    refuses(
      (r) => ((r.run as { fixture: { id: string } }).fixture.id = '/home/SECRET'),
      /identifier/
    ));
  test('a value that is not finite', () => refuses((r) => (work0(r).count = Number.NaN), /whole/));
  test('a negative count', () => refuses((r) => (work0(r).count = -1), /whole/));
  test('a fraction of a count', () => refuses((r) => (work0(r).count = 0.5), /whole/));
  test('an owner outside the allowlist', () =>
    refuses((r) => (work0(r).owner = 'SECRET'), /allowed value/));
  test('another version', () => refuses((r) => (r.version = 2), /version/));
  test('a missing field', () => refuses((r) => delete work0(r).unit, /missing/));
  test('a list over its cap', () =>
    refuses(
      (r) => (work0(r).causes = Array.from({ length: REPORT_LIMITS.items + 1 }, () => 0)),
      /more than/
    ));
  test('a reproduction argument that is a shell string', () =>
    refuses(
      (r) =>
        ((r.decisions as unknown[]) = [
          {
            case: 'grid.commit',
            seed: 7,
            phase: 'transact',
            owner: 'store',
            callers: ['store.transact'],
            counter: 'builds',
            unit: 'build',
            actual: 1,
            target: null,
            limit: 1,
            bound: 'max',
            baseline: 'unavailable',
            delta: null,
            outcome: 'pass',
            reason: null,
            reproduce: ['--case', 'grid.commit; rm -rf SECRET'],
          },
        ]),
      /identifier/
    ));
  test('a deep hostile value costs no more than the rule depth', () => {
    let deep: Record<string, unknown> = {};
    const root = deep;
    for (let i = 0; i < 100_000; i += 1) deep = (deep.x = {}) as Record<string, unknown>;
    const r = clone(knownReport());
    (r.run as Record<string, unknown>).viewport = root;
    expect(validateReport(r).ok).toBe(false);
  });
});

describe('the arithmetic check refuses contradictions', () => {
  const refuses = (edit: (r: Record<string, unknown>) => void, rule: RegExp): void => {
    const r = clone(knownReport());
    edit(r);
    // The shape stays valid: only the arithmetic catches these.
    expect(validateReport(r).ok).toBe(true);
    const result = reconcile(r as unknown as ActionReport);
    expect(result.ok).toBe(false);
    expect(result.errors.join('\n')).toMatch(rule);
  };
  const cache0 = (r: Record<string, unknown>) => (r.caches as Record<string, number>[])[0]!;

  test('hits and misses that exceed the requests (spec: a contradictory measurement)', () =>
    refuses((r) => (cache0(r).hits += 1), /requests, \d+ outcomes/));
  test('miss reasons that do not add up', () =>
    refuses(
      (r) => ((cache0(r) as unknown as { missReasons: object }).missReasons = {}),
      /miss reasons/
    ));
  test('one lost work record with no recorded loss', () =>
    refuses((r) => (r.work as unknown[]).splice(0, 1), /sequence gap/));
  test('a loss in a report that says it is complete', () =>
    refuses((r) => (r.loss = { events: 1, bytes: 10 }), /lost-event/));
  test('a gap in a report that says it is complete', () =>
    refuses((r) => (r.gaps = ['open-span']), /complete report names gaps/));
  test('retained bytes with no charge (an uncharged buffer)', () =>
    refuses((r) => (cache0(r).retainedBytes += 4096), /retained bytes/));
  test('visits that differ from distinct plus repeat visits', () =>
    refuses((r) => {
      cache0(r).distinctVisits = 40;
      cache0(r).repeatVisits = 0;
    }, /distinct/));
  test('entries that differ from admitted minus removed', () =>
    refuses((r) => (cache0(r).entries = 2), /entries/));
  test('a join with no build', () =>
    refuses((r) => {
      cache0(r).builds = 0;
      cache0(r).buildsCompleted = 0;
    }, /join with no build/));
  test('a summary that disagrees with its events', () =>
    refuses((r) => {
      cache0(r).requests += 1;
      cache0(r).bypasses += 1;
    }, /events, \d+ requests/));
  test('a counter that changes its unit', () =>
    refuses((r) => ((r.work as { counter: string }[])[1]!.counter = 'builds'), /changes its unit/));
  test('work on a span of another action', () =>
    refuses((r) => {
      const actions = r.actions as Record<string, unknown>[];
      actions.push({ ...actions[0]!, id: 1 });
      (r.work as { action: number }[])[0]!.action = 1;
    }, /another action/));
  test('a span that ends twice', () =>
    refuses((r) => {
      const l = r.lifecycle as { seq: number; span: number | null; state: string }[];
      const end = l.find((x) => x.span !== null && x.state === 'completed')!;
      const seq =
        Math.max(
          ...[...(r.work as { seq: number }[]), ...(r.cache as { seq: number }[]), ...l].map(
            (x) => x.seq
          )
        ) + 1;
      l.push({ ...end, seq });
    }, /changes after it ends/));
  test('an over-limit cache', () => refuses((r) => (cache0(r).limitEntries = 0), /entry limit/));
  test('an empty cache cannot retain a charge', () =>
    refuses((r) => {
      Object.assign(cache0(r), { admitted: 0, entries: 0 });
    }, /retained bytes without an entry/));
  test('a bypass cannot admit an entry', () =>
    refuses((r) => {
      Object.assign(cache0(r), { bypasses: 3, misses: 0, hits: 0, joins: 0, missReasons: {} });
      for (const event of r.cache as object[])
        Object.assign(event, { outcome: 'bypass', reason: null });
    }, /admission without a distinct miss/));
  test('a retry cannot admit a second entry for the same miss', () =>
    refuses((r) => {
      Object.assign(cache0(r), {
        builds: 2,
        buildsCompleted: 2,
        buildRetries: 1,
        admitted: 2,
        entries: 2,
      });
    }, /admission without a distinct miss/));
  test.each(['limitEntries', 'limitBytes'])(
    'eviction cannot hide admission when %s is zero',
    (limit) =>
      refuses((r) => {
        Object.assign(cache0(r), {
          [limit]: 0,
          entries: 0,
          evicted: 1,
          retainedBytes: 0,
          releasedBytes: 400,
        });
      }, /admission with zero capacity/)
  );
  test('a live entry needs a retained charge', () =>
    refuses((r) => {
      cache0(r).chargedBytes = 0;
      cache0(r).retainedBytes = 0;
    }, /uncharged cache entry/));
  test('an extra build needs an explicit retry or another request', () =>
    refuses((r) => {
      cache0(r).builds = 300;
      cache0(r).buildsCompleted = 300;
    }, /more initial builds/));
  test('a retry counts as another attempt for the same miss', () => {
    const r = knownReport();
    const first = r.caches[0]!;
    const retried = { ...first, builds: 2, buildRetries: 1, buildsAbandoned: 1 };
    expect(checkReport({ ...r, caches: [retried] }).ok).toBe(true);
    expect(checkReport({ ...r, caches: [{ ...retried, buildRetries: 2 }] }).ok).toBe(false);
  });
});

describe('the arithmetic check refuses broken lifecycles (no loss)', () => {
  type L = { seq: number; action: number; span: number | null; state: string; at: number };
  const refuses = (edit: (r: Record<string, unknown>, l: L[]) => void, rule: RegExp): void => {
    const r = clone(knownReport());
    edit(r, r.lifecycle as L[]);
    expect(validateReport(r).ok).toBe(true);
    const result = reconcile(r as unknown as ActionReport);
    expect(result.ok).toBe(false);
    expect(result.errors.join('\n')).toMatch(rule);
  };
  const actionEnd = (l: L[]) => l.find((x) => x.span === null && x.state !== 'started')!;

  test('a second start in place of the end of an action', () =>
    refuses((_, l) => (actionEnd(l).state = 'started'), /the action starts twice/));
  test('an end record whose state differs from the action', () =>
    refuses((_, l) => (actionEnd(l).state = 'cancelled'), /end differs/));
  test('an action that ended with no end record', () =>
    refuses((r, l) => {
      const end = actionEnd(l);
      l.splice(l.indexOf(end), 1);
      // Keep the sequence whole, so only the lifecycle rule can catch it.
      for (const x of [...(r.work as L[]), ...(r.cache as L[]), ...l])
        if (x.seq > end.seq) x.seq -= 1;
    }, /ended, with no end record/));
  test('an action with no start record', () =>
    refuses((r, l) => {
      const start = l.find((x) => x.span === null && x.state === 'started')!;
      l.splice(l.indexOf(start), 1);
      for (const x of [...(r.work as L[]), ...(r.cache as L[]), ...l])
        if (x.seq > start.seq) x.seq -= 1;
    }, /no start record/));
  test('a start time that differs from its record', () =>
    refuses((r) => ((r.actions as { start: number }[])[0]!.start += 0.5), /start differs/));
  test('a lifecycle time that goes back', () => refuses((_, l) => (l.at(-1)!.at = 0), /goes back/));
  test('span identifiers that are not consecutive', () =>
    refuses((r, l) => {
      for (const x of [...(r.work as L[]), ...(r.cache as L[]), ...l]) if (x.span === 1) x.span = 5;
    }, /consecutive/));
  test('work recorded after its span ended', () =>
    refuses((r, l) => {
      const w = (r.work as L[])[1]!;
      const end = l.find((x) => x.span === w.span && x.state === 'completed')!;
      [w.seq, end.seq] = [end.seq, w.seq];
    }, /after its span ended/));
});
