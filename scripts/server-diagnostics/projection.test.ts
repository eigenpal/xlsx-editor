import { describe, expect, test } from 'bun:test';

import { emptyJobRecord } from '../../packages/server/src/isolation/counters.ts';
import { EXIT_ATTRIBUTIONS } from './codes.ts';
import {
  ADMISSION_JOB_RECORD,
  ADMISSION_SPEC,
  type Condition,
  ISOLATION_JOB_RECORD,
  isolationSpec,
  projectAdmission,
  projectCounters,
  projectIsolation,
  projectSupervisor,
  type Projection,
  type SupervisorProjection,
} from './projection.ts';
import { admissionRun, isolationRun, supervisorCounters } from './test-owners.ts';

const zeros = (keys: readonly string[]): Record<string, number> =>
  Object.fromEntries(keys.map((k) => [k, 0]));

const outcomes = (p: Projection): Record<string, string> =>
  p.status === 'refused' ? {} : Object.fromEntries(p.rules.map((r) => [r.id, r.outcome]));
const notPassing = (p: Projection): [string, string][] =>
  Object.entries(outcomes(p)).filter(([, o]) => o !== 'pass');
const refusal = (p: Projection | SupervisorProjection): string | null =>
  p.status === 'refused' ? p.refusal : null;

/** The real executor snapshot with some fields replaced. */
const isolation = (overrides: Record<string, unknown> = {}): Record<string, unknown> => ({
  ...isolationRun().snapshot(),
  ...overrides,
});
const finished = (overrides: Record<string, unknown>): Record<string, unknown> => ({
  ...emptyJobRecord(3, 1),
  worker: 3,
  state: 'exited',
  cleanup: 'verified',
  ...overrides,
});

describe('executor counters of the real owner', () => {
  test('a real snapshot projects complete, passes every rule and tallies its records', () => {
    const p = projectIsolation(isolationRun().snapshot(), { maxWorkers: 2 });
    expect(p.status).toBe('complete');
    expect(notPassing(p)).toEqual([]);
    if (p.status === 'refused') return;
    expect(p.rules).toHaveLength(13);
    expect(p.scalars.killWriteFailures).toBe(0);
    expect(p.lists.jobs).toEqual({
      records: 2,
      tallies: expect.objectContaining({
        state: { cleaned: 1, refused: 1 },
        attribution: { completed: 1, null: 1 },
      }),
    });
  });

  test('an impossible total fails even when every count is small', () => {
    const exits = { ...zeros(EXIT_ATTRIBUTIONS), completed: 1, failed: 1 };
    expect(outcomes(projectIsolation(isolation({ exits }), { maxWorkers: 2 }))).toMatchObject({
      'isolation.exits-le-releases': 'fail',
    });
    expect(
      outcomes(projectIsolation(isolation({ slotsPeak: 3 }), { maxWorkers: 2 }))[
        'isolation.peak-le-workers'
      ]
    ).toBe('fail');
  });

  test('a memory limit without an outside oom reading fails, and an unattributed oom fails', () => {
    const claimed = isolation({
      jobs: [finished({ attribution: 'memory-limit', oomKills: 0 })],
    });
    const p = projectIsolation(claimed, { maxWorkers: 2 });
    expect(
      p.status !== 'refused' && p.rules.find((r) => r.id === 'isolation.memory-limit-proven')
    ).toEqual({ id: 'isolation.memory-limit-proven', outcome: 'fail', failures: 1 });
    const hidden = isolation({
      jobs: [finished({ attribution: 'completed', result: 1, oomKills: 1 })],
    });
    expect(outcomes(projectIsolation(hidden, { maxWorkers: 2 }))['isolation.oom-attributed']).toBe(
      'fail'
    );
    // An unread oom count leaves the rule unavailable, never passed.
    const unread = isolation({ jobs: [finished({ attribution: 'memory-limit', oomKills: null })] });
    expect(
      outcomes(projectIsolation(unread, { maxWorkers: 2 }))['isolation.memory-limit-proven']
    ).toBe('unavailable');
  });

  test('a missing or saturated counter is unavailable, never zero', () => {
    const { releases: _, ...missing } = isolation();
    const p = projectIsolation(missing, { maxWorkers: 2 });
    expect(p.status).toBe('partial');
    if (p.status === 'refused') return;
    expect(p.scalars.releases).toBeNull();
    expect(p.problems).toEqual([{ code: 'missing-counter', field: 'releases' }]);
    expect(outcomes(p)['isolation.releases-le-launches']).toBe('unavailable');
    const saturated = projectIsolation(isolation({ launchRequests: Number.MAX_SAFE_INTEGER }), {
      maxWorkers: 2,
    });
    expect(saturated.status === 'partial' && saturated.problems).toEqual([
      { code: 'saturated', field: 'launchRequests' },
    ]);
    const big = Number.MAX_SAFE_INTEGER - 1;
    const overflow = projectIsolation(
      isolation({ exits: { ...zeros(EXIT_ATTRIBUTIONS), completed: big, failed: big } }),
      { maxWorkers: 2 }
    );
    expect(outcomes(overflow)['isolation.exits-le-releases']).toBe('unavailable');
  });

  test('an unknown field, key, code or a wrong type refuses the whole projection', () => {
    const r = (s: unknown) => refusal(projectIsolation(s, { maxWorkers: 2 }));
    expect(r(isolation({ tenant: 7 }))).toBe('unknown-field');
    expect(r(isolation({ exits: { ...zeros(EXIT_ATTRIBUTIONS), 'zq-secret': 1 } }))).toBe(
      'unknown-field'
    );
    expect(r(isolation({ releases: '1' }))).toBe('invalid-value');
    expect(r(isolation({ releases: 1.5 }))).toBe('invalid-value');
    expect(r(isolation({ jobs: [finished({ state: 'zq-secret' })] }))).toBe('invalid-value');
    expect(r(isolation({ jobs: [finished({ path: '/zq' })] }))).toBe('unknown-field');
    expect(r(isolation({ jobs: [finished({ launchMs: Number.POSITIVE_INFINITY })] }))).toBe(
      'invalid-value'
    );
    expect(r(isolation({ jobs: Array.from({ length: 35 }, () => finished({})) }))).toBe('over-cap');
    expect(r([])).toBe('not-object');
    const getter = isolation();
    Object.defineProperty(getter, 'releases', {
      get: () => {
        throw new Error('zq');
      },
      enumerable: true,
    });
    expect(r(getter)).toBe('invalid-value');
    expect(() => isolationSpec(0)).toThrow();
  });
});

describe('admission counters and records of the real owner', () => {
  test('a real run with two client cancels projects complete and passes every rule', () => {
    const { admission } = admissionRun();
    const p = projectAdmission(admission.counters(), admission.records());
    expect(p.status).toBe('complete');
    expect(notPassing(p)).toEqual([]);
    if (p.status === 'refused') return;
    // A running cancel sends a request; a queued cancel ends the job with a reason only.
    expect(p.tables.cancels!.client).toBe(2);
    expect(p.tables.events!.cancelRequested).toBe(1);
    expect(p.lists.jobs!.tallies.cancelReason).toEqual({ client: 2, null: 1 });
    expect(p.lists.jobs!.tallies.cause).toEqual({ cancelled: 2, completed: 1 });
  });

  test('more cancel requests than reasons fail, and so do outcomes past the submissions', () => {
    const { admission } = admissionRun();
    const real = admission.counters();
    const lying = { ...real, events: { ...real.events, cancelRequested: 3 } };
    expect(outcomes(projectAdmission(lying, admission.records()))).toMatchObject({
      'admission.cancel-requests-le-reasons': 'fail',
    });
    const over = { ...real, events: { ...real.events, coalesced: 9 } };
    expect(outcomes(projectAdmission(over, []))['admission.outcomes-le-submitted']).toBe('fail');
  });

  test('a record that breaks the job budget or links a later retry fails', () => {
    const { admission } = admissionRun();
    const [first] = admission.records();
    const counters = admission.counters();
    const burst = projectAdmission(counters, [
      { ...first, cpuAttemptMicros: first!.cpuJobMicros + 1 },
    ]);
    expect(outcomes(burst)['admission.attempt-within-job-cpu']).toBe('fail');
    const forward = projectAdmission(counters, [{ ...first, retryOf: first!.job + 1 }]);
    expect(outcomes(forward)['admission.retry-links-earlier']).toBe('fail');
  });

  test('a queue wait, a run or a charged elapsed time that its own times contradict fails', () => {
    const { admission } = admissionRun();
    const records = admission.records();
    const started = records.find((r) => r.startedAtMs !== undefined)!;
    const queued = records.find((r) => r.startedAtMs === undefined)!;
    const counters = admission.counters();
    expect(started).toBeDefined();
    expect(queued).toBeDefined();
    const check = (record: object, id: string): string | undefined =>
      outcomes(projectAdmission(counters, [record]))[id];
    expect(
      check({ ...started, queueWaitMs: started.queueWaitMs + 1 }, 'admission.queue-wait-to-start')
    ).toBe('fail');
    expect(
      check({ ...queued, queueWaitMs: queued.queueWaitMs + 1 }, 'admission.queue-wait-to-end')
    ).toBe('fail');
    expect(check({ ...started, runMs: started.runMs + 1 }, 'admission.run-to-end')).toBe('fail');
    // A run longer than the elapsed time charged to its input: the charge missed the run.
    const longRun = {
      ...started,
      runMs: 5,
      endedAtMs: started.startedAtMs! + 5,
      elapsedJobMs: 4,
    };
    expect(check(longRun, 'admission.run-to-end')).toBe('pass');
    expect(check(longRun, 'admission.elapsed-covers-run')).toBe('fail');
  });

  test('missing records leave the record rules unavailable, and own records refuse', () => {
    const { admission } = admissionRun();
    const p = projectAdmission(admission.counters(), undefined);
    expect(p.status).toBe('partial');
    expect(outcomes(p)['admission.attempt-within-job-cpu']).toBe('unavailable');
    expect(projectAdmission({ ...admission.counters(), jobs: [] }, [])).toEqual({
      status: 'refused',
      refusal: 'unknown-field',
    });
    expect(projectAdmission(null, [])).toEqual({ status: 'refused', refusal: 'not-object' });
  });

  test('the admission spec names every key of the real snapshot', () => {
    const real = admissionRun().admission.counters();
    for (const [table, keys] of Object.entries(ADMISSION_SPEC.tables))
      expect([...keys].sort()).toEqual(Object.keys(real[table as keyof typeof real]).sort());
  });
});

describe('the supervisor snapshot of the real owners', () => {
  test('every owner projects complete and every cross-owner rule passes', async () => {
    const { counters, records } = await supervisorCounters();
    const p = projectSupervisor(counters, records, { maxWorkers: 2 });
    expect(p.status).toBe('complete');
    if (p.status === 'refused') return;
    for (const part of Object.values(p.parts)) expect(notPassing(part)).toEqual([]);
    expect(p.cross.map((r) => r.outcome)).toEqual(['pass', 'pass', 'pass', 'pass']);
    const residency = p.parts.residency;
    if (residency.status === 'refused') return;
    // A partial record of refusals reads its absent keys as zero, by the owner's contract.
    expect(residency.tables.refusals!['unknown-session']).toBe(1);
    expect(residency.tables.refusals!.capacity).toBe(0);
    expect(residency.scalars.evictionsCompleted).toBe(1);
  });

  test('a cancel that the supervisor sent without an admission request fails across owners', async () => {
    const { counters, records } = await supervisorCounters();
    const sent = {
      ...counters,
      supervisor: {
        ...counters.supervisor,
        events: { ...counters.supervisor.events, cancelsSent: 2, terminates: 1 },
      },
    };
    const p = projectSupervisor(sent, records, { maxWorkers: 2 });
    expect(
      p.status !== 'refused' && p.cross.filter((r) => r.outcome === 'fail').map((r) => r.id)
    ).toEqual(['cross.cancels-sent-le-requested', 'cross.terminates-le-requested']);
  });

  test('a lost diagnostic event fails the owner loss rule', async () => {
    const { counters, records } = await supervisorCounters();
    const lost = {
      ...counters,
      supervisor: {
        ...counters.supervisor,
        events: { ...counters.supervisor.events, observerFailures: 1 },
      },
      residency: { ...counters.residency, diagnosticFailures: 2 },
    };
    const p = projectSupervisor(lost, records, { maxWorkers: 2 });
    if (p.status === 'refused') throw new Error('refused');
    expect(outcomes(p.parts.supervisor)['supervisor.observer-delivered']).toBe('fail');
    expect(outcomes(p.parts.residency)['residency.diagnostics-delivered']).toBe('fail');
  });

  test('a missing owner is partial and its cross rules are unavailable', async () => {
    const { counters, records } = await supervisorCounters();
    const { admission: _, ...rest } = counters;
    const p = projectSupervisor(rest, records, { maxWorkers: 2 });
    expect(p.status).toBe('partial');
    expect(p.status !== 'refused' && p.cross.map((r) => r.outcome)).toEqual([
      'unavailable',
      'unavailable',
      'unavailable',
      'unavailable',
    ]);
  });

  test('an unknown owner, a foreign residency reason or an unreadable owner refuses', async () => {
    const { counters, records } = await supervisorCounters();
    const r = (c: unknown) => refusal(projectSupervisor(c, records, { maxWorkers: 2 }));
    expect(r({ ...counters, isolation: {} })).toBe('unknown-field');
    expect(
      r({ ...counters, residency: { ...counters.residency, refusals: { 'zq-secret': 1 } } })
    ).toBe('unknown-field');
    const unreadable = { ...counters };
    Object.defineProperty(unreadable, 'transport', {
      get: () => {
        throw new Error('zq');
      },
      enumerable: true,
    });
    expect(r(unreadable)).toBe('invalid-value');
    expect(r(null)).toBe('not-object');
  });
});

describe('hostile owner objects', () => {
  test('a proxy that throws on any read refuses every projection, never throws', () => {
    const hostile = new Proxy(
      {},
      {
        get() {
          throw new Error('read');
        },
        has() {
          throw new Error('has');
        },
        ownKeys() {
          throw new Error('keys');
        },
        getPrototypeOf() {
          throw new Error('prototype');
        },
      }
    );
    expect(refusal(projectSupervisor(hostile, [], { maxWorkers: 2 }))).toBe('invalid-value');
    expect(refusal(projectAdmission(hostile, []))).toBe('invalid-value');
    expect(refusal(projectIsolation(hostile, { maxWorkers: 2 }))).toBe('invalid-value');
    expect(refusal(projectSupervisor({ supervisor: hostile }, [], { maxWorkers: 2 }))).toBe(
      'invalid-value'
    );
  });
});

describe('counters that hold milliseconds', () => {
  test('a fractional queue wait sum or cancel acknowledgement passes; a fractional count refuses', () => {
    const { admission } = admissionRun();
    const real = admission.counters();
    const timed = { ...real, events: { ...real.events, queueWaitMs: 2.75 } };
    expect(projectAdmission(timed, admission.records()).status).toBe('complete');
    const counted = { ...real, events: { ...real.events, admitted: 2.5 } };
    expect(refusal(projectAdmission(counted, admission.records()))).toBe('invalid-value');
    expect(projectIsolation(isolation({ cancelAckMsMax: 0.25 }), { maxWorkers: 2 }).status).toBe(
      'complete'
    );
    expect(refusal(projectIsolation(isolation({ releases: 0.25 }), { maxWorkers: 2 }))).toBe(
      'invalid-value'
    );
  });
});

describe('generic specs', () => {
  test('a rule over an unknown table or an empty sum is handled without a throw', () => {
    const p = projectCounters(
      {
        scalars: ['a'],
        tables: {},
        lists: {},
        rules: [
          { id: 'x', left: { total: 'nothing' }, op: 'le', right: { scalar: 'a' } },
          { id: 'y', left: { sum: [] }, op: 'eq', right: { constant: 0 } },
        ],
      },
      { a: 1 }
    );
    expect(outcomes(p)).toEqual({ x: 'unavailable', y: 'pass' });
  });

  test('a span check reads two times of one record, and an unread time is unavailable', () => {
    const spec = {
      scalars: [],
      tables: {},
      lists: {
        rows: {
          cap: 4,
          fields: {
            from: { kind: 'ms', nullable: true },
            to: { kind: 'ms' },
            span: { kind: 'ms' },
          },
          rules: [
            {
              id: 'span',
              when: { always: true },
              require: { field: 'span', op: 'eq-diff', from: 'from', to: 'to' },
            },
          ],
        },
      },
      rules: [],
    } as const;
    const project = (rows: object[]) => outcomes(projectCounters(spec, { rows }))['span'];
    expect(project([{ from: 2, to: 7, span: 5 }])).toBe('pass');
    expect(project([{ from: 2, to: 7, span: 4 }])).toBe('fail');
    expect(project([{ from: null, to: 7, span: 5 }])).toBe('unavailable');
  });

  test('every record rule reads only fields of its own record spec', () => {
    const fieldsOf = (c: Condition): string[] => {
      if ('always' in c) return [];
      if ('all' in c) return c.all.flatMap(fieldsOf);
      if ('other' in c) return [c.field, c.other];
      if ('from' in c) return [c.field, c.from, c.to];
      return [c.field];
    };
    for (const spec of [ISOLATION_JOB_RECORD, ADMISSION_JOB_RECORD])
      for (const rule of spec.rules)
        for (const f of [...fieldsOf(rule.when), ...fieldsOf(rule.require)])
          expect({ rule: rule.id, field: f, known: f in spec.fields }).toMatchObject({
            known: true,
          });
  });
});
