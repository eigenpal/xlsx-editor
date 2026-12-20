import { describe, expect, test } from 'bun:test';

import { compareToOracle, driveScenario, expectScenario } from './oracle.ts';
import { collect, type Collected } from './recorder.ts';
import { reconcile, type Reconciliation } from './reconcile.ts';
import { SECRET, standardScenario, testRecorder } from './test-support.ts';

function standardRun(): {
  trace: Collected;
  namespace: ReturnType<typeof testRecorder>['namespace'];
} {
  const { recorder, clocks, namespace } = testRecorder();
  driveScenario(standardScenario(), recorder, clocks);
  return { trace: collect(recorder), namespace };
}

/** The counts of jobs by end cause: what a count-only check compares. */
const endCounts = (r: Reconciliation): Record<string, number> => {
  const out: Record<string, number> = {};
  for (const j of r.jobs) out[String(j.end)] = (out[String(j.end)] ?? 0) + 1;
  return out;
};

describe('the oracle', () => {
  test('derives the expected answer by hand-checkable arithmetic', () => {
    const e = expectScenario(standardScenario());
    const [j1, j2, j3, j4, j5, j6] = SECRET.jobs;
    expect([...e.ends.entries()]).toEqual([
      [j1, 'completed'],
      [j2, 'lost'],
      [j3, 'memory-limit'],
      [j4, 'cancelled'],
      [j5, 'completed'],
      [j6, 'expired'],
    ]);
    expect([...e.exits.values()]).toEqual([
      'completed',
      'worker-lost',
      'memory-limit',
      'cancelled',
      'completed',
      null,
    ]);
    expect([...e.lastPhase.values()]).toEqual([
      'publishing',
      'validating',
      'calculating',
      'queued',
      'serializing',
      null,
    ]);
    // Useful: the last attempt of job 1 and job 5. Everything else, including the CPU of the
    // superseded job and the failed first attempt, stays discarded.
    expect(e.cpuUsefulMicros).toBe(3_000 + 13_000);
    expect(e.cpuDiscardedMicros).toBe(1_000 + 5_000 + 7_000 + 11_000);
  });

  test('agrees with the reconciliation of the driven trace on every set and total', () => {
    const { trace, namespace } = standardRun();
    const r = reconcile(trace);
    expect(r.complete).toBe(true);
    expect(compareToOracle(expectScenario(standardScenario()), r, namespace)).toEqual([]);
  });
});

describe('faults that keep every count', () => {
  test('two swapped end causes keep the counts but fail the sets', () => {
    const { trace, namespace } = standardRun();
    const r = reconcile(trace);
    const jobs = [...r.jobs];
    const a = jobs[1]!;
    const b = jobs[2]!;
    jobs[1] = { ...a, end: b.end };
    jobs[2] = { ...b, end: a.end };
    const swapped = { ...r, jobs };
    expect(endCounts(swapped)).toEqual(endCounts(r));
    expect(compareToOracle(expectScenario(standardScenario()), swapped, namespace)).toEqual([
      { check: 'end', job: a.job },
      { check: 'end', job: b.job },
    ]);
  });

  test('a supersession that names the wrong replacement keeps the count but fails the link', () => {
    const { trace, namespace } = standardRun();
    const wrong = namespace.peek('job', SECRET.jobs[0]!);
    const events = trace.events.map((e) => (e.kind === 'supersede' ? { ...e, related: wrong } : e));
    const r = reconcile({ ...trace, events });
    expect(r.jobs.filter((j) => j.supersededBy !== null)).toHaveLength(1);
    const mismatches = compareToOracle(expectScenario(standardScenario()), r, namespace);
    expect(mismatches).toContainEqual({
      check: 'superseded-by',
      job: namespace.peek('job', SECRET.jobs[3]!),
    });
  });

  test('CPU charged to the wrong attempt keeps the job total but fails useful and discarded CPU', () => {
    const { trace, namespace } = standardRun();
    const first = namespace.peek('attempt', SECRET.attempts[0]!);
    const second = namespace.peek('attempt', SECRET.attempts[1]!);
    // Exchange the readings of the two attempts of job 1, and keep the charges consistent: the
    // first end charges 3,000 and the final job CPU stays 4,000.
    const events = trace.events.map((e) => {
      if (e.kind === 'end' && e.attempt === first) return { ...e, value: 3_000 };
      if (e.kind !== 'cpu' || (e.attempt !== first && e.attempt !== second)) return e;
      const value = e.attempt === first ? e.value! * 3 : e.value! / 3;
      return { ...e, value };
    });
    const r = reconcile({ ...trace, events });
    expect(r.findings).toEqual([]);
    expect(compareToOracle(expectScenario(standardScenario()), r, namespace)).toEqual([
      { check: 'useful-cpu', job: null },
      { check: 'discarded-cpu', job: null },
    ]);
  });

  test('a missing or an extra job fails the job set', () => {
    const { trace, namespace } = standardRun();
    const r = reconcile(trace);
    const fewer = { ...r, jobs: r.jobs.slice(1) };
    expect(compareToOracle(expectScenario(standardScenario()), fewer, namespace)).toContainEqual({
      check: 'job-set',
      job: 1,
    });
    const scenario = standardScenario();
    const smaller = { ...scenario, jobs: scenario.jobs.slice(0, 5) };
    expect(compareToOracle(expectScenario(smaller), r, namespace)).toContainEqual({
      check: 'job-set',
      job: 6,
    });
  });
});
