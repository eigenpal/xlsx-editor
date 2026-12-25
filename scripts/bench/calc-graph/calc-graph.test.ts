// The formula benchmark parts (workbook-formulas task 7.1); the evidence verdicts are in
// `evidence.test.ts`. Test-only. Nothing here starts a process, a worker, a unit or a container,
// or generates or measures a workload at the caps: the workloads run at their tiny sizes, the
// caps are closed forms, the pass runs over fake outside readings, the evidence is synthetic,
// and the study entry refuses a mismatched profile.
import { describe, expect, test } from 'bun:test';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import * as engine from '../../../packages/server/src/formula-engine/engine-limits';
import { validateExecutorConfig } from '../../../packages/server/src/isolation/config';
import { CPU_PERIOD_MICROS, DESIGN_PROFILE } from '../../../packages/server/src/isolation/limits';
import {
  DESIGN_ENVELOPE,
  STUDY_KINDS,
  availableKind,
  checkStudyConfig,
  expectedSliceFiles,
  makeStudyConfig,
} from '../../server-isolation/study-envelope';
import { resolveSupervisorLimits } from '../../../packages/server/src/supervisor/limits';
import { CASE_IDS, type CaseId } from './cases';
import { DOUBLE_UNITS, DOUBLE_WORKLOADS } from './doubles';
import {
  EVIDENCE_SCHEMA,
  type CpuStat,
  type PassRecord,
  type WorkerLimitsText,
  checkBenchEvidence,
  checkPass,
  expectedLimits,
  profileWorkloads,
  windowRepeats,
} from './evidence';
import { type MemoryEvents, recordsBound, reportedCounts, runPass, workerMicros } from './pass';
import {
  type BenchOp,
  REVISION_BASE,
  VERIFY_RECORDS,
  benchRevision,
  createBenchHandlers,
  routeOf,
} from './payload';
import { BENCH_PROFILE, PROFILE_ID, profileSha256 } from './profile';
import {
  BENCH_SUPERVISOR_LIMITS,
  benchRows,
  passLowering,
  passReusable,
  meterTotals,
  runStudy,
  studyRecords,
  windowsOf,
} from './study';
import { PINS, goodEvidence, goodPass } from './test-fixtures';
import { CAP_FIELDS, checkTable, checkWork } from './work-check';
import { BENCH_WORKLOADS, TINY_SIZES, capSize, timedOf } from './workload-table';
import {
  CALC_WORKLOAD_KINDS,
  type CalcWorkloadKind,
  calcAnswers,
  calcCounts,
  calcExtent,
  calcExpected,
  calcMutations,
  calcWorkload,
  oracleAccepts,
} from './workloads';
import type { PreparedWorkload, Workload, WorkloadSize } from './workload-types';

const root = join(import.meta.dir, '../../..');

describe('the profile and the kind entry', () => {
  test('quote the owning modules exactly', () => {
    expect(BENCH_PROFILE.caps).toEqual({
      'formula-cells': engine.MAX_FORMULA_CELLS,
      'build-code-units': engine.MAX_BUILD_CODE_UNITS,
      'graph-references': engine.MAX_GRAPH_REFERENCES,
      'run-steps': engine.MAX_RUN_STEPS,
      'text-code-units': engine.MAX_TEXT_CODE_UNITS,
    });
    expect(BENCH_PROFILE.cpuPeriodMicros as number).toBe(CPU_PERIOD_MICROS);
    expect(BENCH_PROFILE.passes.normal.cpuQuotaMicros as number).toBe(
      DESIGN_PROFILE.worker.cpuQuotaMicros
    );
    expect(BENCH_PROFILE.passes['slowdown-4x'].cpuQuotaMicros * 4).toBe(
      DESIGN_PROFILE.worker.cpuQuotaMicros
    );
    expect({ ...BENCH_PROFILE.worker } as Record<string, number>).toEqual({
      memoryMaxBytes: DESIGN_PROFILE.worker.memoryBytes,
      swapMaxBytes: 0,
      pidsMax: DESIGN_PROFILE.worker.pids,
    });
    expect(BENCH_PROFILE.calibrationMs).toBe(250);
    expect(BENCH_PROFILE.minSlowdownRatio).toBe(3);
    expect(BENCH_PROFILE.judgeUsageMicros as number).toBe(
      4 * BENCH_PROFILE.passes['slowdown-4x'].cpuQuotaMicros
    );
    expect(BENCH_PROFILE.maxRepeats).toBe(80);
    expect(BENCH_PROFILE.windowUsageMicros).toBe(400_000);
    expect(BENCH_PROFILE.windowSizing).toBe('extend-once');
    expect(profileSha256()).toMatch(/^[0-9a-f]{64}$/);
    expect(profileSha256({ ...BENCH_PROFILE, minSlowdownRatio: 2 })).not.toBe(profileSha256());
  });

  test('agree with the study configuration', () => {
    expect(availableKind('formula')).toBe(STUDY_KINDS.formula);
    expect(STUDY_KINDS.formula).toMatchObject({
      available: true,
      supervisor: STUDY_KINDS.formula.supervisor,
      payload: STUDY_KINDS.formula.payload,
      profileId: PROFILE_ID,
      evidenceSchema: EVIDENCE_SCHEMA,
      testMeter: true,
    });
    expect([...STUDY_KINDS.formula.cases]).toEqual([...CASE_IDS]);
    expect(Object.isFrozen(STUDY_KINDS.formula)).toBe(true);
    for (const rel of [
      STUDY_KINDS.formula.supervisor,
      STUDY_KINDS.formula.payload,
      STUDY_KINDS.formula.profileModule,
      STUDY_KINDS.formula.catalogModule,
    ])
      expect(existsSync(join(root, rel))).toBe(true);
  });

  test('the study entry refuses a mismatched profile before starting a pass', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'bench-study-'));
    try {
      const ns = 'xstuabc123';
      const work = join(dir, ns);
      const pins = {
        commit: 'c'.repeat(40),
        seccompSha256: '1'.repeat(64),
        gateBundleSha256: '2'.repeat(64),
        payloadBundleSha256: '3'.repeat(64),
        imageId: `sha256:${'4'.repeat(64)}`,
        node: 'v24.1.0',
      };
      const reading = (part: 'parent' | 'work', unit: string) => ({
        unit,
        limits: { ...DESIGN_ENVELOPE[part] },
        files: expectedSliceFiles(DESIGN_ENVELOPE[part]),
      });
      const config = makeStudyConfig({
        kind: 'formula',
        spec: STUDY_KINDS.formula,
        cases: [...CASE_IDS],
        executor: {
          namespace: ns,
          containerTool: '/usr/bin/docker',
          serviceTool: '/usr/bin/systemctl',
          busTool: '/usr/bin/busctl',
          containerSocket: '/run/user/1000/docker.sock',
          userRuntimeDir: '/run/user/1000',
          cgroupRoot: '/sys/fs/cgroup/user.slice/user-1000.slice/user@1000.service',
          stateDir: join(work, 'state'),
          imageId: pins.imageId,
          seccompProfile: { path: '/pin/seccomp.json', sha256: pins.seccompSha256 },
          gateBundle: { path: join(work, 'bundles/gate.mjs'), sha256: pins.gateBundleSha256 },
          payloadBundle: {
            path: join(work, 'bundles/payload.mjs'),
            sha256: pins.payloadBundleSha256,
          },
        },
        profile: { id: PROFILE_ID, sha256: profileSha256() },
        pins,
        envelope: {
          parent: reading('parent', `${ns}.slice`),
          work: reading('work', `${ns}-work.slice`),
        },
        work,
      });
      expect(validateExecutorConfig(config.executor).ok).toBe(true);
      expect(checkStudyConfig(config).ok).toBe(true);
      const file = join(dir, 'study-config.json');
      writeFileSync(
        file,
        JSON.stringify({ ...config, profile: { ...config.profile, sha256: '0'.repeat(64) } })
      );
      let passes = 0;
      expect(
        await runStudy(file, async () => {
          passes++;
          throw new Error('never');
        })
      ).toBe(false);
      expect(passes).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('lower only the worker quota of the slowdown pass', () => {
    expect(passLowering('normal')).toBeUndefined();
    expect(passLowering('slowdown-4x')).toEqual({ worker: { cpuQuotaMicros: 25_000 } });
  });

  test('pass the raw supervisor limits, so the supervisor owns transport and own', () => {
    const resolved = resolveSupervisorLimits(BENCH_SUPERVISOR_LIMITS);
    expect(resolved.ok).toBe(true);
    // The resolved object carries `transport` and `own`, which a raw limits input refuses.
    if (resolved.ok) expect(Object.keys(resolved.value)).toContain('transport');
    expect(Object.keys(BENCH_SUPERVISOR_LIMITS).sort()).toEqual(['residency', 'supervisor']);
  });
});

describe('the result rows and the pass handoff', () => {
  test('fail every row on a gap without a case', () => {
    expect(benchRows(['normal', 'slowdown-4x'], [{ case: 'slowdown-4x' }])).toEqual([
      { case: 'normal', pass: true },
      { case: 'slowdown-4x', pass: false },
    ]);
    expect(benchRows(['normal', 'slowdown-4x'], [{}])).toEqual([
      { case: 'normal', pass: false },
      { case: 'slowdown-4x', pass: false },
    ]);
    // A calibration over the target has no case: it fails the whole study.
    const over = goodEvidence(
      goodPass('normal', { sample: (s, i) => (i === 3 ? { ...s, wallMicros: 260_000 } : s) })
    );
    const check = checkBenchEvidence(over, PINS);
    expect(check.accepted).toBe(false);
    expect(benchRows([...CASE_IDS], check.gaps).every((r) => !r.pass)).toBe(true);
  });

  test('write the verdicts that the evidence check computes again', () => {
    const header = { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...PINS } };
    const good = studyRecords(header, CASE_IDS, [goodPass('normal'), goodPass('slowdown-4x')]);
    expect(good.accepted).toBe(true);
    expect(good.rows.every((r) => r.pass)).toBe(true);
    const saved = JSON.parse(JSON.stringify(good.evidence)) as unknown;
    expect(checkBenchEvidence(saved, PINS)).toMatchObject({ accepted: true, gaps: [] });
    const late = goodPass('normal', {
      sample: (s, i) => (i === 0 ? { ...s, wallMicros: 250_001 } : s),
    });
    const bad = studyRecords(header, CASE_IDS, [late, goodPass('slowdown-4x')]);
    expect(bad.accepted).toBe(false);
    expect(bad.rows.some((r) => r.pass)).toBe(false);
    expect(bad.evidence.verdicts.accepted).toBe(false);
    const savedBad = JSON.parse(JSON.stringify(bad.evidence)) as unknown;
    expect(checkBenchEvidence(savedBad, PINS).gaps).toEqual([{ code: 'calibration-over' }]);
  });

  test('count the meter records of a pass against the executor totals', async () => {
    const { pass } = await fakePass({ table: DOUBLE_WORKLOADS.slice(0, 1) });
    const counts = { accepted: pass.records, dropped: 0, callbackErrors: 0 };
    expect(meterTotals(counts, pass)).toEqual({ ...counts, recorded: pass.records });
    expect(meterTotals(null, pass)).toBeNull();
    expect(meterTotals(counts, null)).toBeNull();
    // One record that the pass did not bind to an operation.
    const extra = meterTotals({ ...counts, accepted: pass.records + 1 }, pass);
    expect(checkPass(goodPass('normal', { pass: { meter: extra } }), { live: true })).toEqual([
      { code: 'meter-incomplete', case: 'normal' },
    ]);
  });

  test('reuse a namespace only after a clean supervisor close, reap and store removal', () => {
    expect(passReusable(goodPass('normal'))).toBe(true);
    for (const pass of [
      { reap: 'leftovers' },
      { storeRemoved: false },
      { workerGroupsLeft: 1 },
      { workerGroupsLeft: null },
      { supervisorClose: null },
      { supervisorClose: { ...goodPass('normal').supervisorClose!, heldSlots: 1 } },
      { supervisorClose: { ...goodPass('normal').supervisorClose!, sessionsRetained: 1 } },
    ] as Partial<PassRecord>[])
      expect(passReusable(goodPass('normal', { pass }))).toBe(false);
    const repeats = windowsOf(
      goodPass('normal', { sample: (s, i) => ({ ...s, window: { ...s.window!, repeats: i + 1 } }) })
    );
    expect([...repeats.values()]).toEqual(BENCH_WORKLOADS.map((_, i) => i + 1));
  });
});

describe('the deterministic work check', () => {
  /** The work check of a prepared workload against its own timed result. */
  const checkSelf = (w: Workload, p: PreparedWorkload, size: WorkloadSize = 'tiny') => {
    const t = p.timed();
    if (t.status !== 'done') throw new Error('limit');
    return checkWork(w, p, size, { ...t.summarize(), units: t.units, exact: t.exact() });
  };

  test('passes for every double at its recorded count', () => {
    for (const w of DOUBLE_WORKLOADS) {
      const p = w.prepare('tiny');
      expect(p.units).toBe(DOUBLE_UNITS[w.id as keyof typeof DOUBLE_UNITS]);
      expect(checkSelf(w, p)).toMatchObject({ ok: true, size: 1, units: p.units, results: 8 });
      expect(() => w.prepare('caps')).toThrow('double-size');
    }
  });

  test('passes for every real workload at its tiny size, with exact answers', () => {
    expect(checkTable(BENCH_WORKLOADS)).toBeNull();
    expect(BENCH_WORKLOADS.map((w) => w.id)).toEqual([...CALC_WORKLOAD_KINDS]);
    expect(BENCH_WORKLOADS.every((w) => !w.double)).toBe(true);
    expect(profileWorkloads()).toEqual([...CALC_WORKLOAD_KINDS]);
    for (const w of BENCH_WORKLOADS) {
      const p = w.prepare('tiny');
      const kind = w.id as CalcWorkloadKind;
      expect(p.size).toBe(calcExpected(kind, TINY_SIZES[kind]));
      const t = p.timed();
      expect(t.status).toBe('done');
      if (t.status === 'done') expect(t.exact()).toBe(w.unit === 'run');
      expect(checkSelf(w, p)).toMatchObject({
        ok: true,
        size: p.size,
        units: w.unitsAt(p.size),
        results: w.resultsAt(p.size),
      });
    }
  });

  test('derives the closed forms that the generated workloads show at small sizes', () => {
    for (const w of BENCH_WORKLOADS) {
      const kind = w.id as CalcWorkloadKind;
      for (const n of [1, 2, 3, TINY_SIZES[kind], TINY_SIZES[kind] + 1]) {
        const g = calcWorkload(kind, n);
        const results = w.unit === 'run' ? calcAnswers(g).size : calcExtent(kind, n).formulas;
        const count = calcExpected(kind, n);
        expect({ kind, n, units: w.unitsAt(count), results: w.resultsAt(count) }).toEqual({
          kind,
          n,
          units: g.expected,
          results,
        });
        expect(calcCounts(g)[w.cap]).toBe(g.expected);
      }
    }
  });

  test('sizes each real workload at its cap by closed form, generating nothing', () => {
    for (const w of BENCH_WORKLOADS) {
      const kind = w.id as CalcWorkloadKind;
      const n = capSize(kind);
      const max = CAP_FIELDS.get(w.cap)!.max;
      expect(w.sizeOf('caps')).toBe(n);
      expect(w.unitsAt(n)).toBe(max);
      expect(w.unitsAt(n) + w.granularity).toBeGreaterThan(max);
      expect(w.unitsAt(n + 1)).toBe(w.unitsAt(n) + w.granularity);
      expect(w.resultsAt(n)).toBeGreaterThan(0);
      expect(w.resultsAt(n)).toBeLessThanOrEqual(engine.MAX_FORMULA_CELLS);
    }
  });

  test('binds the timed result: a skipped or changed timed call fails', () => {
    for (const w of BENCH_WORKLOADS) {
      const p = w.prepare('tiny');
      const t = p.timed();
      if (t.status !== 'done') throw new Error('limit');
      const s = { ...t.summarize(), units: t.units };
      // A timed call that did nothing has no results.
      expect(checkWork(w, p, 'tiny', { results: 0, digest: 0, units: 0, exact: false }).ok).toBe(
        false
      );
      expect(checkWork(w, p, 'tiny', { ...s, digest: s.digest ^ 1, exact: t.exact() })).toEqual({
        ok: false,
        reason: 'answer-mismatch',
      });
      if (w.unit === 'run')
        expect(checkWork(w, p, 'tiny', { ...s, exact: false })).toEqual({
          ok: false,
          reason: 'answer-mismatch',
        });
    }
  });

  test('fails the timed result of each changed source of a workload', () => {
    let checked = 0;
    let sameResult = 0;
    for (const w of BENCH_WORKLOADS) {
      const kind = w.id as CalcWorkloadKind;
      const p = w.prepare('tiny');
      for (const { mutation, workload } of calcMutations(calcWorkload(kind, TINY_SIZES[kind]))) {
        const t = timedOf(workload);
        const measured =
          t.status === 'done'
            ? { ...t.summarize(), units: t.units, exact: t.exact() }
            : { results: 0, digest: 0, units: 0, exact: false };
        const got = checkWork(w, p, 'tiny', measured);
        checked++;
        if (!got.ok) continue;
        // A change can leave every result as it was and change only the work (a missing dirty
        // cell, a longer text that no result reads). The measured result is then the same
        // result, and the boundary passes of the prepared source refuse the changed source.
        const own = p.timed();
        if (own.status !== 'done') throw new Error('limit');
        expect({
          kind,
          mutation,
          summary: { results: measured.results, digest: measured.digest },
        }).toEqual({
          kind,
          mutation,
          summary: own.summarize(),
        });
        expect(oracleAccepts(workload)).toBe(false);
        sameResult++;
      }
    }
    expect(checked).toBeGreaterThan(BENCH_WORKLOADS.length);
    expect(sameResult).toBeLessThan(checked / 4);
  });

  test('fails a closed form, a count off by one, a wrong cap, a throw or a count below the cap', () => {
    const [build, run] = DOUBLE_WORKLOADS as [Workload, Workload];
    const b = build.prepare('tiny');
    const tb = b.timed();
    if (tb.status !== 'done') throw new Error('limit');
    const mb = { ...tb.summarize(), units: tb.units, exact: false };
    const off = (units: number): Workload => ({ ...build, unitsAt: () => units });
    expect(checkWork(off(b.units + 1), { ...b, units: b.units + 1 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'not-limited-below',
    });
    expect(checkWork(off(b.units - 1), { ...b, units: b.units - 1 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'not-done-at-units',
    });
    expect(checkWork(build, { ...b, units: b.units + 1 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'units-mismatch',
    });
    expect(checkWork(build, { ...b, size: 2 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'size-mismatch',
    });
    expect(checkWork(build, { ...b, results: 9 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'results-mismatch',
    });
    expect(checkWork(build, b, 'tiny', { ...mb, results: 7 })).toEqual({
      ok: false,
      reason: 'results-mismatch',
    });
    for (const units of [1, 0, -1, 1.5, Number.NaN, engine.MAX_FORMULA_CELLS + 1])
      expect(checkWork(build, { ...b, units }, 'tiny', mb)).toEqual({
        ok: false,
        reason: 'units-invalid',
      });
    expect(checkWork(build, { ...b, granularity: 2 }, 'tiny', mb)).toEqual({
      ok: false,
      reason: 'units-invalid',
    });
    // At `caps` the size must be the closed form of the caps; a double has size 0 there.
    expect(checkWork(build, b, 'caps', mb)).toEqual({ ok: false, reason: 'size-mismatch' });
    expect(checkWork({ ...build, sizeOf: () => 1 }, b, 'caps', mb)).toEqual({
      ok: false,
      reason: 'units-not-at-cap',
    });
    // The step double stops at its own cap below the units: a claimed text cap is wrong.
    const r = run.prepare('tiny');
    const tr = r.timed();
    if (tr.status !== 'done') throw new Error('limit');
    expect(
      checkWork({ ...run, cap: 'text-code-units' }, r, 'tiny', {
        ...tr.summarize(),
        units: tr.units,
        exact: tr.exact(),
      })
    ).toEqual({ ok: false, reason: 'wrong-cap' });
    const throwing = {
      ...b,
      oracle: () => {
        throw new Error('x');
      },
    };
    expect(checkWork(build, throwing, 'tiny', mb)).toEqual({ ok: false, reason: 'threw' });
    expect(CAP_FIELDS.get('run-steps')).toEqual({
      field: 'maxRunSteps',
      max: engine.MAX_RUN_STEPS,
    });
  });

  test('refuses a malformed table', () => {
    const w = DOUBLE_WORKLOADS[0]!;
    expect(checkTable([])).toBe('table-empty');
    expect(checkTable(Array.from({ length: 17 }, (_, i) => ({ ...w, id: `w${i}` })))).toBe(
      'table-too-large'
    );
    expect(checkTable([{ ...w, id: '../x' }])).toBe('id-invalid');
    expect(checkTable([w, w])).toBe('id-repeated');
    expect(checkTable([{ ...w, cap: 'stress' as never }])).toBe('cap-unknown');
  });
});

describe('the payload', () => {
  const signal = new AbortController().signal;

  test('encodes a fixed route in each revision', () => {
    for (const op of ['prepare', 'measure', 'verify', 'confirm'] as const)
      for (const size of ['caps', 'tiny'] as const)
        for (const index of [0, 2]) {
          const rev = benchRevision({ op, size, index });
          expect(routeOf(rev, 3)).toEqual({ op, size, index });
        }
    expect(benchRevision({ op: 'prepare', size: 'caps', index: 0 })).toBe(REVISION_BASE);
    for (const bad of [
      REVISION_BASE - 1,
      REVISION_BASE + 0x400,
      REVISION_BASE + 3,
      1.5,
      '8192',
      null,
    ])
      expect(routeOf(bad, 3)).toBeNull();
    expect(() => benchRevision({ op: 'prepare', size: 'caps', index: 0x80 })).toThrow();
  });

  test('verifies the measured result itself, then confirms the window result', async () => {
    const reported: number[] = [];
    const h = createBenchHandlers(DOUBLE_WORKLOADS, (v) => reported.push(v));
    const call = (revision: number) =>
      Promise.resolve().then(() => h.compute!({ revision, signal }));
    const rev = (op: BenchOp, index = 1, size: WorkloadSize = 'tiny') =>
      benchRevision({ op, size, index });
    await expect(call(rev('measure'))).rejects.toThrow('not-prepared');
    await expect(call(rev('prepare', 1, 'caps'))).rejects.toThrow('double-size');
    await call(rev('prepare'));
    await expect(call(rev('verify'))).rejects.toThrow('not-measured');
    await expect(call(rev('confirm'))).rejects.toThrow('not-measured');
    await call(rev('measure'));
    await call(rev('verify'));
    expect(reported.slice(0, 3)).toEqual([1, DOUBLE_UNITS['double-run-steps'], 8]);
    expect(reported).toHaveLength(VERIFY_RECORDS.length);
    // The verify operation released the result: a second verify has nothing to check.
    await expect(call(rev('verify'))).rejects.toThrow('not-measured');
    await call(rev('measure'));
    await call(rev('measure'));
    await call(rev('confirm'));
    await expect(call(rev('confirm'))).rejects.toThrow('not-measured');
    await expect(call(rev('measure', 0))).rejects.toThrow('not-prepared');
    await expect(call(REVISION_BASE + 0x3ff)).rejects.toThrow('revision');
  });

  test('fails the verify operation of a timed call that skipped its work', async () => {
    const noop = DOUBLE_WORKLOADS.map((w) => ({
      ...w,
      prepare: (size: WorkloadSize): PreparedWorkload => ({
        ...w.prepare(size),
        timed: () => ({
          status: 'done',
          units: w.unitsAt(w.sizeOf(size)),
          summarize: () => ({ results: 0, digest: 0 }),
          exact: () => false,
        }),
      }),
    }));
    for (let index = 0; index < noop.length; index++) {
      const h = createBenchHandlers(noop);
      const go = (op: BenchOp) =>
        Promise.resolve().then(() =>
          h.compute!({ revision: benchRevision({ op, size: 'tiny', index }), signal })
        );
      await go('prepare');
      await go('measure');
      await expect(go('verify')).rejects.toThrow('work');
    }
  });

  test('reads start, four work records and complete of a verify operation', () => {
    // The capsule wiring is covered by the bundle test; here only the record order matters.
    const records = [
      { kind: 1, tMicros: 10, value: 0 },
      ...[1, 124, 8, 77].map((value, i) => ({ kind: 2, tMicros: 11 + i, value })),
      { kind: 3, tMicros: 20, value: 0 },
    ];
    expect(reportedCounts(records)).toEqual({ size: 1, units: 124, results: 8, digest: 77 });
    expect(reportedCounts(records.slice(0, 4).concat(records.slice(-1)))).toBeNull();
    expect(
      reportedCounts([...records.slice(0, -1), { kind: 6, tMicros: 20, value: 0 }])
    ).toBeNull();
    expect(reportedCounts(records.map((r, i) => (i === 2 ? { ...r, value: -1 } : r)))).toBeNull();
    expect(workerMicros(records)).toBe(10);
    expect(workerMicros(records.slice(1))).toBeNull();
    expect(workerMicros([...records, { kind: 7, tMicros: 21, value: 1 }])).toBeNull();
  });
});

const stat = (usage: number, periods: number, throttled: number): CpuStat => ({
  usageMicros: usage,
  periods,
  throttled,
  throttledMicros: throttled * 75_000,
});

interface FakeOptions {
  readonly id?: CaseId;
  readonly limits?: () => WorkerLimitsText | null;
  readonly cpu?: (call: number) => CpuStat | null;
  readonly group?: (call: number) => string | null;
  readonly memoryEvents?: () => MemoryEvents | null;
  readonly table?: readonly Workload[];
  readonly repeats?: ReadonlyMap<string, number>;
}

/** One pass over the tiny doubles, in process, with fake outside readings and meter records. */
async function fakePass(o: FakeOptions = {}) {
  const table = o.table ?? DOUBLE_WORKLOADS;
  const id = o.id ?? 'normal';
  const log: string[] = [];
  let work: number[] = [];
  const h = createBenchHandlers(table, (v) => work.push(v));
  const signal = new AbortController().signal;
  let t = 0;
  let cpuCalls = 0;
  let groupCalls = 0;
  const pass = await runPass(
    id,
    table,
    'tiny',
    {
      async submit(revision) {
        const route = routeOf(revision, table.length)!;
        log.push(`${route.op}:${route.index}`);
        work = [];
        const start = { kind: 1, tMicros: ++t, value: 0 };
        try {
          await h.compute!({ revision, signal });
          const records = [
            start,
            ...work.map((value) => ({ kind: 2, tMicros: ++t, value })),
            { kind: 3, tMicros: (t += 500), value: 0 },
          ];
          return { completed: true, wallMicros: 1000, records };
        } catch {
          return {
            completed: false,
            wallMicros: 1000,
            records: [start, { kind: 6, tMicros: ++t, value: 0 }],
          };
        }
      },
      async group() {
        log.push('group');
        return o.group ? o.group(groupCalls++) : 'g1';
      },
      async limits() {
        log.push('limits');
        return o.limits ? o.limits() : expectedLimits(id);
      },
      async cpu() {
        log.push('cpu');
        cpuCalls++;
        if (o.cpu) return o.cpu(cpuCalls);
        // With five readings per workload, the last span covers eight operations.
        const units = cpuCalls + 7 * Math.floor(cpuCalls / 5);
        return stat(units * 50_000, units, 0);
      },
      async memoryEvents() {
        log.push('events');
        return o.memoryEvents ? o.memoryEvents() : { oom: 0, oomKill: 0, max: 0 };
      },
      async memoryPeak() {
        log.push('peak');
        return 4096;
      },
    },
    o.repeats
  );
  return { pass, log, submits: log.filter((l) => l.includes(':')) };
}

/** A pass over `table` whose submit returns the records that `edit` gives for each operation. */
async function fakePassWith(
  table: readonly Workload[],
  edit: (
    op: string,
    records: { kind: number; tMicros: number; value: number }[]
  ) => {
    kind: number;
    tMicros: number;
    value: number;
  }[]
) {
  const h = createBenchHandlers(table, (v) => work.push(v));
  const signal = new AbortController().signal;
  let work: number[] = [];
  let t = 0;
  let cpu = 0;
  const pass = await runPass('normal', table, 'tiny', {
    async submit(revision) {
      const route = routeOf(revision, table.length)!;
      work = [];
      await h.compute!({ revision, signal });
      const records = [
        { kind: 1, tMicros: ++t, value: 0 },
        ...work.map((value) => ({ kind: 2, tMicros: ++t, value })),
        { kind: 3, tMicros: (t += 500), value: 0 },
      ];
      return { completed: true, wallMicros: 1000, records: edit(route.op, records) };
    },
    group: async () => 'g1',
    limits: async () => expectedLimits('normal'),
    cpu: async () => stat(++cpu * 50_000, cpu, 0),
    memoryEvents: async () => ({ oom: 0, oomKill: 0, max: 0 }),
    memoryPeak: async () => 4096,
  });
  return { pass };
}

describe('one pass', () => {
  test('preflights, then prepares, measures, verifies and runs a window for each workload', async () => {
    const { pass, log } = await fakePass({ table: DOUBLE_WORKLOADS.slice(0, 1) });
    // One timed operation used 50 ms of CPU: the window repeats it to reach 400 ms.
    expect(windowRepeats(50_000)).toBe(8);
    expect(log).toEqual([
      'events',
      'group',
      'limits',
      'cpu',
      'prepare:0',
      'cpu',
      'measure:0',
      'cpu',
      'verify:0',
      'cpu',
      ...Array(8).fill('measure:0'),
      'cpu',
      'confirm:0',
      'group',
      'events',
      'peak',
    ]);
    expect(pass.stopped).toBeNull();
    expect(pass.groupStable).toBe(true);
    const s = pass.samples[0]!;
    expect(s.reported).toMatchObject({
      size: 1,
      units: DOUBLE_UNITS['double-build-cells'],
      results: 8,
    });
    expect(s.expected).toEqual({ size: 1, units: DOUBLE_UNITS['double-build-cells'], results: 8 });
    expect(s.workerMicros).toBe(500);
    expect(s.window).toMatchObject({ repeats: 8, wallMicros: 8000, confirmed: true });
    // prepare, measure and confirm two records each, verify six, and two for each repeat.
    expect(pass.records).toBe(2 + 2 + 6 + 8 * 2 + 2);
  });

  test('keeps every repeat when a faster window needs more work than the first operation predicted', async () => {
    const table = DOUBLE_WORKLOADS.slice(0, 1);
    // The first operation takes 20 ms of CPU. Its 20 repeats take only 120 ms.
    const readings = [0, 0, 20_000, 20_000, 140_000, 422_000];
    const { pass, submits } = await fakePass({
      table,
      cpu: (n) => stat(readings[n - 1]!, n, 0),
    });
    expect(pass.stopped).toBeNull();
    const s = pass.samples[0]!;
    expect(s.wallMicros).toBe(1000);
    expect(s.window).toMatchObject({
      repeats: 67,
      wallMicros: 67_000,
      atEstimate: stat(140_000, 5, 0),
      confirmed: true,
    });
    expect(submits).toHaveLength(67 + 4);
    const slow = await fakePass({
      table,
      id: 'slowdown-4x',
      repeats: new Map([[s.workload, s.window!.repeats]]),
    });
    expect(slow.pass.stopped).toBeNull();
    expect(slow.submits).toEqual(submits);
    expect(slow.pass.samples[0]!.window).not.toHaveProperty('atEstimate');
  });

  test('caps the extra work and refuses a missing final CPU reading', async () => {
    const table = DOUBLE_WORKLOADS.slice(0, 1);
    const { pass, submits } = await fakePass({
      table,
      cpu: (n) => (n === 6 ? null : stat(n * 50_000, n, 0)),
    });
    expect(pass.stopped?.op).toBe('window-cpu');
    expect(submits.filter((op) => op === 'measure:0')).toHaveLength(1 + 64);
    expect(submits).not.toContain('confirm:0');
    const capped = await fakePass({
      table,
      cpu: (n) => stat([0, 0, 50_000, 50_000, 50_001, 300_000][n - 1]!, n, 0),
    });
    expect(capped.pass.stopped).toBeNull();
    expect(capped.pass.samples[0]!.window?.repeats).toBe(BENCH_PROFILE.maxRepeats);
  });

  test('a slow pass cannot invent or exceed the normal repeat count', async () => {
    const table = DOUBLE_WORKLOADS.slice(0, 1);
    for (const n of [undefined, 0, 1.5, BENCH_PROFILE.maxRepeats + 1]) {
      const repeats = n === undefined ? new Map<string, number>() : new Map([[table[0]!.id, n]]);
      const { pass, submits } = await fakePass({ id: 'slowdown-4x', table, repeats });
      expect(pass.stopped?.op).toBe('window-repeats');
      expect(submits).toEqual(['prepare:0', 'measure:0', 'verify:0']);
    }
  });

  test('reuses the window repeats of the normal pass', async () => {
    const repeats = new Map(DOUBLE_WORKLOADS.map((w) => [w.id, 2]));
    const { pass, submits } = await fakePass({ id: 'slowdown-4x', repeats });
    expect(pass.stopped).toBeNull();
    expect(pass.samples.map((s) => s.window?.repeats)).toEqual([2, 2, 2]);
    // prepare, measure, verify, two window measures and confirm for each workload.
    expect(submits).toHaveLength(DOUBLE_WORKLOADS.length * 6);
  });

  test('runs no operation when the limits, the group or the memory events are wrong', async () => {
    const want = expectedLimits('normal');
    const cases: FakeOptions[] = [
      { limits: () => null },
      { limits: () => ({ ...want, cpuMax: 'max 100000' }) },
      { limits: () => ({ ...want, memoryMax: 'max' }) },
      { limits: () => ({ ...want, swapMax: '1' }) },
      { limits: () => ({ ...want, pidsMax: 'max' }) },
      { id: 'slowdown-4x', limits: () => want },
      { group: () => null },
      { memoryEvents: () => null },
    ];
    for (const o of cases) {
      const { pass, submits } = await fakePass(o);
      expect(submits).toEqual([]);
      expect(pass.stopped?.op).toMatch(/^preflight-/);
      expect(pass.samples).toEqual([]);
    }
  });

  test('starts no further engine operation after a missing CPU reading', async () => {
    // The CPU readings of one workload: before prepare, the baseline, after measure, then the
    // two readings of the window (one timed operation of 50 ms gives eight repeats).
    const expected: [number, string[], string][] = [
      [1, [], 'cpu'],
      [2, ['prepare:0'], 'cpu'],
      [3, ['prepare:0', 'measure:0'], 'cpu'],
      [4, ['prepare:0', 'measure:0', 'verify:0'], 'window-cpu'],
      [5, ['prepare:0', 'measure:0', 'verify:0', ...Array(8).fill('measure:0')], 'window-cpu'],
    ];
    for (const [missing, submits, op] of expected) {
      const run = await fakePass({
        table: DOUBLE_WORKLOADS.slice(0, 1),
        cpu: (n) => (n === missing ? null : stat(n * 50_000, n, 0)),
      });
      expect({ missing, submits: run.submits }).toEqual({ missing, submits });
      expect(run.pass.stopped).toEqual({ workload: 'double-build-cells', op });
    }
  });

  test('stops at any operation whose meter records do not bind to it', async () => {
    const start = { kind: 1, tMicros: 10, value: 0 };
    const end = { kind: 3, tMicros: 20, value: 0 };
    const work = [1, 2, 3, 4].map((value, i) => ({ kind: 2, tMicros: 11 + i, value }));
    expect(recordsBound('prepare', [start, end])).toBe(true);
    expect(recordsBound('verify', [start, ...work, end])).toBe(true);
    for (const op of ['prepare', 'measure', 'confirm'] as const) {
      expect(recordsBound(op, [{ kind: 7, tMicros: 1, value: 1 }])).toBe(false);
      expect(recordsBound(op, [start])).toBe(false);
      expect(recordsBound(op, [start, work[0]!, end])).toBe(false);
      expect(recordsBound(op, [start, { ...end, kind: 6 }])).toBe(false);
      expect(recordsBound(op, [start, { ...end, tMicros: 9 }])).toBe(false);
      expect(recordsBound(op, [start, end, { kind: 7, tMicros: 21, value: 1 }])).toBe(false);
    }
    expect(recordsBound('verify', [start, ...work.slice(1), end])).toBe(false);
    // A submit that completes with only a dropped record stops the pass at that operation.
    const ops = ['prepare', 'measure', 'verify', 'confirm'] as const;
    for (const op of ops) {
      const { pass } = await fakePassWith(DOUBLE_WORKLOADS.slice(0, 1), (route, records) =>
        route === op ? [{ kind: 7, tMicros: 1, value: 1 }] : records
      );
      const want = op === 'confirm' ? 'confirm-records' : `${op}-records`;
      expect({ op, stopped: pass.stopped?.op }).toEqual({ op, stopped: want });
    }
    // The same in one repeat of the window.
    let measures = 0;
    const { pass } = await fakePassWith(DOUBLE_WORKLOADS.slice(0, 1), (route, records) =>
      route === 'measure' && ++measures === 3 ? [start] : records
    );
    expect(pass.stopped?.op).toBe('window-measure-records');
  });

  test('checks both clocks during calibration and on every timed repeat', async () => {
    for (const index of [1, 2, 4]) {
      for (const duration of [0, 1002, 1001]) {
        let measures = 0;
        const { pass } = await fakePassWith(DOUBLE_WORKLOADS.slice(0, 1), (route, records) => {
          if (route === 'measure' && ++measures === index)
            records[1]!.tMicros = records[0]!.tMicros + duration;
          return records;
        });
        expect(pass.stopped?.op ?? null).toBe(
          duration === 1001 ? null : index === 1 ? 'measure-wall' : 'window-measure-wall'
        );
      }
    }
  });

  test('stops at a changed worker group and at a skipped timed call', async () => {
    const changed = await fakePass({ group: (n) => (n === 0 ? 'g1' : 'g2') });
    expect(changed.pass.stopped).toEqual({ workload: 'double-build-cells', op: 'group-changed' });
    expect(changed.pass.groupStable).toBe(false);
    const noop = DOUBLE_WORKLOADS.map((w) => ({
      ...w,
      prepare: (size: WorkloadSize): PreparedWorkload => ({
        ...w.prepare(size),
        timed: () => ({
          status: 'done',
          units: w.unitsAt(w.sizeOf(size)),
          summarize: () => ({ results: 8, digest: 0 }),
          exact: () => true,
        }),
      }),
    }));
    const skipped = await fakePass({ table: noop });
    expect(skipped.pass.stopped).toEqual({ workload: 'double-build-cells', op: 'verify' });
    expect(skipped.pass.samples[0]).toMatchObject({ verified: false, reported: null });
  });
});
