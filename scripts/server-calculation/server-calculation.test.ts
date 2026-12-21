// The workbook open and read study (server-workbook-calculation task 2.2). Test-only. Nothing here
// starts a process, a worker, a unit or a container, or reads a workbook: the case runner runs
// over fake parts, the outside readings come from a fake source, and the evidence is synthetic.
import { describe, expect, test } from 'bun:test';
import { existsSync } from 'node:fs';
import { join } from 'node:path';
import type { GroupUsage } from '../../packages/server/src/isolation/cgroup';
import { CPU_PERIOD_MICROS, DESIGN_PROFILE } from '../../packages/server/src/isolation/limits';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import type {
  SupervisorCloseReport,
  WorkbookSupervisor,
} from '../../packages/server/src/supervisor/supervisor';
import { STUDY_KINDS, availableKind } from '../server-isolation/study-envelope';
import * as limitsProfile from '../server-limits/profile';
import { CASE_IDS, CASE_STEPS, SAMPLE_PLAN, STEP_CODE } from './cases';
import { type Gap, caseReusable, checkCase } from './evidence';
import type { Exercise } from './exercise-types';
import { type ObserverSource, createObserver } from './observations';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from './profile';
import { type CaseParts, runCase } from './study-run';
import { GOOD_LIMITS, goodSample, zeroTelemetry } from './test-fixtures';

const root = join(import.meta.dir, '../..');
const codes = (gaps: readonly Gap[]) => gaps.map((g) => g.code);

describe('the profile and the kind entry', () => {
  test('quote the design worker group and resolve the supervisor limits', () => {
    const w = WORKBOOK_PROFILE.worker;
    expect(w.memoryMaxBytes as number).toBe(DESIGN_PROFILE.worker.memoryBytes);
    expect(w.cpuQuotaMicros as number).toBe(DESIGN_PROFILE.worker.cpuQuotaMicros);
    expect(w.cpuPeriodMicros as number).toBe(CPU_PERIOD_MICROS);
    expect(w.pidsMax as number).toBe(DESIGN_PROFILE.worker.pids);
    expect(w.swapMaxBytes).toBe(0);
    expect(resolveSupervisorLimits(WORKBOOK_PROFILE.supervisor).ok).toBe(true);
    expect('transport' in WORKBOOK_PROFILE.supervisor).toBe(false);
    expect(profileSha256()).toMatch(/^[0-9a-f]{64}$/);
    expect(profileSha256({ ...WORKBOOK_PROFILE, maxSamples: 33 })).not.toBe(profileSha256());
    expect(PROFILE_ID).not.toBe(limitsProfile.PROFILE_ID);
  });

  test('agree with the study kind entry', () => {
    const spec = STUDY_KINDS.workbook;
    expect(availableKind('workbook')).toBe(spec);
    expect(spec).toMatchObject({
      available: true,
      supervisor: 'scripts/server-calculation/study.ts',
      payload: 'packages/server/src/supervisor/payload-workbook.ts',
      profileModule: 'scripts/server-calculation/profile.ts',
      catalogModule: 'scripts/server-calculation/cases.ts',
      profileId: PROFILE_ID,
      evidenceSchema: 'server-calculation-evidence/5',
      testMeter: false,
    });
    expect([...spec.cases]).toEqual([...CASE_IDS]);
    expect('completeCases' in spec).toBe(false);
    expect(Object.isFrozen(spec) && Object.isFrozen(spec.cases)).toBe(true);
    // The parent supplies the exercise and the production payload; these are this study's own.
    for (const rel of [spec.supervisor, spec.profileModule, spec.catalogModule])
      expect(existsSync(join(root, rel))).toBe(true);
  });

  test('name fixed step codes for each case, from open and load to close', () => {
    for (const id of CASE_IDS) {
      const steps = CASE_STEPS[id];
      expect(steps.slice(0, 2)).toEqual(['open', 'load']);
      expect(steps.at(-1)).toBe('close');
      expect(steps.every((s) => STEP_CODE.test(s))).toBe(true);
      expect(new Set(steps).size).toBe(steps.length);
    }
  });
});

const usage = (over: Partial<GroupUsage> = {}): GroupUsage => ({
  memoryPeakBytes: 48 << 20,
  memoryCurrentBytes: 40 << 20,
  oom: 0,
  oomKill: 0,
  memoryMaxEvents: 0,
  cpuUsageMicros: 120_000,
  cpuThrottled: 0,
  pidsPeak: 8,
  pidsMaxEvents: 0,
  ...over,
});

function fakeSource(groups: () => readonly string[] | null): ObserverSource & { reads: string[] } {
  const reads: string[] = [];
  return {
    reads,
    workerGroups: async () => groups(),
    matchesLaunch: (group, n) => group === `g${n}`,
    limits: async (g) => (reads.push(`limits:${g}`), { ...GOOD_LIMITS }),
    usage: async (g) => (reads.push(`usage:${g}`), usage()),
    pidsCurrent: async (g) => (reads.push(`pids:${g}`), 7),
    workOomKills: async () => 0,
  };
}

describe('the outside readings', () => {
  test('read the limits and usage of exactly one worker group', async () => {
    let groups: readonly string[] | null = ['g1'];
    const source = fakeSource(() => groups);
    let t = 0;
    const o = createObserver(source, () => (t += 10), 32, ['open', 'recover', 'close']);
    const opened = await o.sample('open');
    expect(opened).toEqual(goodSample('open', 10));
    expect(Object.isFrozen(opened)).toBe(true);
    expect(Object.isFrozen(opened.limits)).toBe(true);
    expect(Reflect.set(opened, 'step', 'other')).toBe(false);
    expect(Reflect.set(opened.limits!, 'pidsMax', 0)).toBe(false);
    expect(o.samples[0]).toEqual(goodSample('open', 10));
    groups = ['g1', 'g2'];
    expect(await o.sample('recover')).toMatchObject({
      workerGroups: 2,
      limits: null,
      pidsCurrent: null,
    });
    groups = null;
    expect(await o.sample('close')).toMatchObject({ workerGroups: null, limits: null });
    expect(source.reads).toEqual(['limits:g1', 'usage:g1', 'pids:g1']);
    expect(o.samples.map((s) => s.step)).toEqual(['open', 'recover', 'close']);
  });

  test('refuse a label outside the plan and more than the sample bound', async () => {
    const labels = ['open', 'load', 'read'];
    const o = createObserver(
      fakeSource(() => ['g1']),
      () => 1,
      2,
      labels
    );
    for (const bad of ['', 'Open', '../x', 'a'.repeat(49), 'private-step', 'loads'])
      await expect(o.sample(bad)).rejects.toThrow('sample-step');
    await o.sample('open');
    await o.sample('load');
    await expect(o.sample('read')).rejects.toThrow('sample-limit');
    // Calls at the same time take capacity before any read: only one of two fits in one slot.
    const one = createObserver(
      fakeSource(() => ['g1']),
      () => 1,
      1,
      labels
    );
    const both = await Promise.allSettled([one.sample('open'), one.sample('load')]);
    expect(both.map((r) => r.status)).toEqual(['fulfilled', 'rejected']);
    expect(String((both[1] as PromiseRejectedResult).reason)).toContain('sample-limit');
    expect(one.samples.map((s) => s.step)).toEqual(['open']);
  });
});

const CLEAN_CLOSE: SupervisorCloseReport = {
  residents: 0,
  jobsCancelled: 0,
  unverifiedCleanups: 0,
  sessionsRetained: 0,
  retainedStorageBytes: 0,
  heldSlots: 0,
};

interface FakeOptions {
  readonly open?: boolean;
  readonly prepare?: boolean;
  readonly compose?: boolean;
  readonly close?: () => Promise<SupervisorCloseReport>;
  /** Microseconds that the synthetic clock jumps at a logged call, by its log name. */
  readonly jumps?: Readonly<Record<string, number>>;
}

/** Fake parts that log every call, with a fake supervisor whose close gives a report. */
function fakeParts(o: FakeOptions = {}) {
  let t = 0;
  const calls: string[] = [];
  // Each call moves the synthetic clock by its jump, so a test can make any step late.
  const log = {
    push(name: string) {
      t += o.jumps?.[name] ?? 0;
      return calls.push(name);
    },
  };
  const hooks: Parameters<CaseParts['compose']>[0][] = [];
  const supervisor = {
    close: o.close ?? (async () => (log.push('supervisor-close'), CLEAN_CLOSE)),
  } as unknown as WorkbookSupervisor;
  const parts: CaseParts = {
    open: async () => (
      log.push('open'),
      o.open === false ? null : { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' }
    ),
    prepare: async () => (
      log.push('prepare'),
      o.prepare === false ? null : fakeSource(() => ['g1'])
    ),
    compose(h) {
      log.push('compose');
      hooks.push(h);
      return o.compose === false
        ? { ok: false, reason: 'transport-limits' }
        : { ok: true, value: supervisor };
    },
    launches: () => 1,
    closeExecutor: async () => (log.push('executor-close'), 'clean'),
    workerGroupsLeft: async () => (log.push('groups'), 0),
    disposeStore: async () => (log.push('dispose'), true),
    loseWorker: async () => void log.push('lose'),
    now: () => (t += 100),
  };
  return { parts, log: calls, hooks, advance: (micros: number) => (t += micros) };
}

/** An exercise that composes, samples each step and reports the fixed steps. */
const honest: Exercise = async (rig) => {
  rig.compose({});
  for (const [step] of SAMPLE_PLAN[rig.caseId]) await rig.sample(step);
  return {
    case: rig.caseId,
    steps: CASE_STEPS[rig.caseId].map((step) => ({ step, outcome: 'ok' })),
    counts: { loads: 1, computeOps: 0 },
    pass: true,
  };
};

const CLEANUP = ['supervisor-close', 'executor-close', 'groups', 'dispose'];

describe('one case', () => {
  test('composes once, samples each step and always cleans up in order', async () => {
    const { parts, log } = fakeParts();
    const r = await runCase('stored-values', parts, honest);
    expect(log).toEqual(['open', 'prepare', 'compose', ...CLEANUP]);
    expect(r.fault).toBeNull();
    expect(r.samples.map((s) => s.step)).toEqual(['load', 'before-close']);
    expect(r.supervisorClose).toEqual({ ...CLEAN_CLOSE });
    // The fake supervisor emits no event: the summary holds every key at zero.
    expect(r.telemetry).toEqual(zeroTelemetry());
    expect(caseReusable(r)).toBe(true);
    // The honest stand-in has the right steps but not the production counts or readings.
    expect(codes(checkCase(r))).not.toContain('steps-mismatch');
    expect(codes(checkCase(r))).toContain('counts-invalid');
  });

  test('records a fixed fault and still cleans up', async () => {
    const throws: Exercise = async (rig) => {
      rig.compose({});
      throw new Error('x');
    };
    const twice: Exercise = async (rig) => {
      rig.compose({});
      rig.compose({});
      return honest(rig);
    };
    const never: Exercise = async () => honest({} as never);
    const silent: Exercise = (rig) => honest({ ...rig, compose: () => ({}) as never });
    const runs: [string, FakeOptions, Exercise, string[]][] = [
      ['exercise-threw', {}, throws, ['open', 'prepare', 'compose', ...CLEANUP]],
      ['exercise-threw', {}, twice, ['open', 'prepare', 'compose', ...CLEANUP]],
      [
        'compose',
        { compose: false },
        honest,
        ['open', 'prepare', 'compose', 'executor-close', 'groups', 'dispose'],
      ],
      ['exercise-threw', {}, never, ['open', 'prepare', 'executor-close', 'groups', 'dispose']],
      ['not-composed', {}, silent, ['open', 'prepare', 'executor-close', 'groups', 'dispose']],
      ['activation', { open: false }, honest, ['open', 'executor-close', 'groups', 'dispose']],
      [
        'prepare',
        { prepare: false },
        honest,
        ['open', 'prepare', 'executor-close', 'groups', 'dispose'],
      ],
    ];
    for (const [fault, options, exercise, calls] of runs) {
      const { parts, log } = fakeParts(options);
      const r = await runCase('recover', parts, exercise);
      expect({ fault: r.fault, log }).toEqual({ fault, log: calls });
      expect(codes(checkCase(r))).toContain('case-fault');
    }
  });

  test('stops at the case deadline and aborts the exercise signal', async () => {
    const { parts, log } = fakeParts();
    let aborted = false;
    const stuck: Exercise = async (rig) => {
      rig.compose({});
      await new Promise<void>((resolve) => rig.signal.addEventListener('abort', () => resolve()));
      aborted = rig.signal.aborted;
      return new Promise(() => {});
    };
    const r = await runCase('read-pages', parts, stuck, {
      ...WORKBOOK_PROFILE,
      caseDeadlineMs: 20,
    });
    expect(r.fault).toBe('deadline');
    expect(aborted).toBe(true);
    expect(log).toEqual(['open', 'prepare', 'compose', ...CLEANUP]);
  });

  test('spends one budget from the case start, and fails a late result or cleanup', async () => {
    const budget = { ...WORKBOOK_PROFILE, caseDeadlineMs: 1_000 };
    const over = 1_000_001;
    // A slow preparation leaves no budget: the exercise never starts.
    const slow = fakeParts({ jumps: { prepare: over } });
    const r1 = await runCase('stored-values', slow.parts, honest, budget);
    expect({ fault: r1.fault, log: slow.log }).toEqual({
      fault: 'deadline',
      log: ['open', 'prepare', 'executor-close', 'groups', 'dispose'],
    });
    // A result that returns after the budget is late, even when it says pass.
    const lateResult = fakeParts();
    const tardy: Exercise = async (rig) => {
      const out = await honest(rig);
      lateResult.advance(over);
      return out;
    };
    const r2 = await runCase('stored-values', lateResult.parts, tardy, budget);
    expect({ fault: r2.fault, pass: r2.exercise?.pass }).toEqual({ fault: 'deadline', pass: true });
    expect(lateResult.log).toEqual(['open', 'prepare', 'compose', ...CLEANUP]);
    // A late cleanup step still lets every later step run, then fails the case.
    for (const step of CLEANUP) {
      const parts = fakeParts({ jumps: { [step]: over } });
      const r = await runCase('stored-values', parts.parts, honest, budget);
      expect({ step, fault: r.fault, log: parts.log }).toEqual({
        step,
        fault: 'cleanup-late',
        log: ['open', 'prepare', 'compose', ...CLEANUP],
      });
    }
    // The race timer takes only the remaining budget: 999 ms of 1 s went to preparation.
    const rest = fakeParts({ jumps: { prepare: 999_000 } });
    const stuck: Exercise = async (rig) => {
      rig.compose({});
      return new Promise(() => {});
    };
    const began = performance.now();
    const r3 = await runCase('stored-values', rest.parts, stuck, budget);
    expect(r3.fault).toBe('deadline');
    expect(performance.now() - began).toBeLessThan(500);
    expect(rest.log).toEqual(['open', 'prepare', 'compose', ...CLEANUP]);
  });

  test('keeps cleaning after a failed close and counts dropped events', async () => {
    const failing = fakeParts({
      close: async () => {
        throw new Error('close');
      },
    });
    const r = await runCase('revocation', failing.parts, honest);
    expect(r.fault).toBe('close');
    expect(failing.log.slice(-3)).toEqual(['executor-close', 'groups', 'dispose']);
    expect(caseReusable(r)).toBe(false);
    const noisy = fakeParts();
    const chatty: Exercise = async (rig) => {
      const out = await honest(rig);
      const onEvent = noisy.hooks[0]!.onEvent!;
      const onResidency = noisy.hooks[0]!.onResidencyEvent!;
      // Two supervisor and two residency events share one bound of two.
      for (let i = 0; i < 2; i++) onEvent({ kind: 'refused' } as never);
      for (let i = 0; i < 2; i++) onResidency({ step: 'launched' } as never);
      expect(rig.events).toHaveLength(2);
      expect(rig.residencyEvents).toHaveLength(0);
      return out;
    };
    const dropped = await runCase('revocation', noisy.parts, chatty, {
      ...WORKBOOK_PROFILE,
      maxEvents: 2,
    });
    expect(dropped.eventsDropped).toBe(2);
    expect(codes(checkCase(dropped))).toContain('events-dropped');
    // An event without a fixed code is counted as `unknown`; none of its text is kept.
    expect(dropped.telemetry.unknown).toBe(2);
  });

  test('keeps its event recordings private: the exercise reads only frozen copies', async () => {
    const fake = fakeParts();
    const retired = {
      kind: 'worker-retired',
      worker: 1,
      cause: 'close',
      attribution: 'memory-limit',
      limit: 'memory',
      cleanup: 'verified',
      pidsEvents: 0,
      peakMemoryBytes: null,
      cpuMicros: null,
    };
    const opened = { kind: 'workbook-opened', worker: 1, mode: 'new', work: { cells: 13 } };
    let seen: unknown[] = [];
    const tamper: Exercise = async (rig) => {
      const out = await honest(rig);
      // A read before an event shows none; a read after it shows the event.
      expect(rig.events).toHaveLength(0);
      expect(rig.residencyEvents).toHaveLength(0);
      fake.hooks[0]!.onEvent!(opened as never);
      fake.hooks[0]!.onEvent!(retired as never);
      fake.hooks[0]!.onResidencyEvent!({ step: 'worker-lost', reason: null } as never);
      // The sender changes its own objects after the send: the recording keeps what it sent.
      retired.attribution = 'closed';
      opened.work.cells = 14;
      const events = rig.events as unknown as Record<string, any>[];
      const residency = rig.residencyEvents as unknown as Record<string, any>[];
      expect(events.map((e) => e.attribution ?? e.work.cells)).toEqual([13, 'memory-limit']);
      // Every way to remove, hide or change missing evidence throws, at every level.
      expect(() => events.pop()).toThrow(TypeError);
      expect(() => events.splice(0)).toThrow(TypeError);
      expect(() => events.push(events[0]!)).toThrow(TypeError);
      expect(() => (events.length = 0)).toThrow(TypeError);
      expect(() => (events[1]!.attribution = 'closed')).toThrow(TypeError);
      expect(() => (events[1]!.limit = 'none')).toThrow(TypeError);
      expect(() => delete events[1]!.cleanup).toThrow(TypeError);
      expect(() => (events[0]!.work.cells = 14)).toThrow(TypeError);
      expect(() => residency.pop()).toThrow(TypeError);
      expect(() => (residency[0]!.step = 'completed')).toThrow(TypeError);
      seen = [...events];
      return out;
    };
    const r = await runCase('stored-values', fake.parts, tamper);
    expect(r.fault).toBeNull();
    expect(seen).toHaveLength(2);
    expect(r.telemetry['exit.memory-limit']).toBe(1);
    expect(r.telemetry['limit.memory']).toBe(1);
    expect(r.telemetry['exit.closed']).toBe(0);
    expect(r.telemetry['opened.new']).toBe(1);
    expect(r.telemetry['residency.worker-lost']).toBe(1);
    expect(r.eventsDropped).toBe(0);
    expect(codes(checkCase(r))).toContain('telemetry-mismatch');
    // An event that is not plain data, or is too deep, is never kept: it counts as dropped.
    const odd = fakeParts();
    const sends: Exercise = async (rig) => {
      const out = await honest(rig);
      odd.hooks[0]!.onEvent!({ kind: 'refused', reason: () => 0 } as never);
      odd.hooks[0]!.onEvent!({ kind: 'refused', a: { b: { c: { d: {} } } } } as never);
      expect(rig.events).toHaveLength(0);
      return out;
    };
    const dropped = await runCase('stored-values', odd.parts, sends);
    expect(dropped.eventsDropped).toBe(2);
    expect(codes(checkCase(dropped))).toContain('events-dropped');
  });

  test('forwards the planned loss only after composition', async () => {
    const { parts, log } = fakeParts();
    const losing: Exercise = async (rig) => {
      await expect(rig.loseWorker()).rejects.toThrow('loss-none');
      rig.compose({});
      await rig.loseWorker();
      return honest({ ...rig, compose: () => ({}) as never });
    };
    const r = await runCase('recover', parts, losing);
    expect(r.fault).toBeNull();
    expect(log).toEqual(['open', 'prepare', 'compose', 'lose', ...CLEANUP]);
  });

  test('keeps only the contract fields and allowlisted strings of the exercise result', async () => {
    const { parts } = fakeParts();
    const extra: Exercise = async (rig) => {
      const out = await honest(rig);
      return {
        ...out,
        case: 'private-case',
        steps: [...out.steps.slice(1), { step: 'private-step', outcome: 'private-text' }],
        counts: { cells: 13, privateCounter42: 1, 'bad key': 2, pages: -3, sessionsOpen: 0.5 },
        secret: 'x',
      } as never;
    };
    const r = await runCase('stored-values', parts, extra);
    expect(Object.keys(r.exercise!).sort()).toEqual(['case', 'counts', 'pass', 'steps']);
    expect(r.exercise!.case as string).toBe('');
    expect(r.exercise!.steps.at(-1)).toEqual({ step: '', outcome: '' });
    expect({ ...r.exercise!.counts }).toEqual({ cells: 13, '': 2, pages: -1, sessionsOpen: -1 });
    expect(JSON.stringify(r)).not.toMatch(/private|bad key|secret/);
    const got = codes(checkCase(r));
    for (const c of ['steps-mismatch', 'counts-invalid', 'counts-mismatch'] as const)
      expect(got).toContain(c);
  });
});
