// The verdicts of the formula benchmark evidence (workbook-formulas task 7.1, design D6,
// "Target"). Test-only. Every pass record and evidence file here is synthetic
// (`test-fixtures.ts`): the counts are closed forms at the caps, which generate nothing, and the
// CPU readings grow by fixed steps. Nothing here runs a workload, a process or a worker.
import { describe, expect, test } from 'bun:test';
import type { CaseId } from './cases';
import { DOUBLE_WORKLOADS } from './doubles';
import {
  CLOCK_MARGIN_MICROS,
  type CpuStat,
  type Gap,
  type OpSample,
  type PassRecord,
  calibration,
  checkBenchEvidence,
  checkPass,
  evaluateBenchEvidence,
  expectedLimits,
  parseCpuStat,
  parseMemoryEvents,
  profileWorkloads,
  slowdownRatios,
  windowRepeats,
} from './evidence';
import { PROFILE_ID } from './profile';
import { type PassEdits, PINS, goodEvidence, goodPass } from './test-fixtures';
import { BENCH_WORKLOADS } from './workload-table';

const stat = (usage: number, periods: number, throttled: number): CpuStat => ({
  usageMicros: usage,
  periods,
  throttled,
  throttledMicros: throttled * 75_000,
});

/** One gap of `code` for each workload of the profile, in order. */
const each = (code: Gap['code'], id: CaseId, suffix = ''): Gap[] =>
  profileWorkloads().map((field) => ({ code, case: id, field: `${field}${suffix}` }));

const codes = (gaps: readonly Gap[]) => gaps.map((g) => g.code);

describe('verdicts', () => {
  test('parse cpu.stat and memory.events strictly', () => {
    const text =
      'usage_usec 5000\nuser_usec 4000\nsystem_usec 1000\nnr_periods 20\nnr_throttled 12\nthrottled_usec 900000\n';
    expect(parseCpuStat(text)).toEqual({
      usageMicros: 5000,
      periods: 20,
      throttled: 12,
      throttledMicros: 900000,
    });
    expect(parseCpuStat('usage_usec 5000\n')).toBeNull();
    expect(
      parseCpuStat('usage_usec -1\nnr_periods 1\nnr_throttled 0\nthrottled_usec 0\n')
    ).toBeNull();
    expect(
      parseMemoryEvents('low 0\nhigh 0\nmax 3\noom 0\noom_kill 0\noom_group_kill 0\n')
    ).toEqual({
      oom: 0,
      oomKill: 0,
      max: 3,
    });
    expect(parseMemoryEvents('max 3\noom 0\n')).toBeNull();
  });

  test('accept a good pass and complete evidence', () => {
    expect(checkPass(goodPass('normal'), { live: true })).toEqual([]);
    expect(checkPass(goodPass('slowdown-4x'), { live: true })).toEqual([]);
    const check = checkBenchEvidence(goodEvidence(), PINS);
    expect(check).toMatchObject({
      accepted: true,
      work: true,
      slowdown: true,
      calibration: { verdict: 'within', micros: 200_000 },
      gaps: [],
    });
    expect(check.ratios.every((r) => r.ratio === 4)).toBe(true);
  });

  test('check the preflight, the limits, memory, the group, the close and the cleanup', () => {
    const gapsOf = (pass: Partial<PassRecord>) =>
      checkPass(goodPass('slowdown-4x', { pass }), { live: true });
    expect(gapsOf({ preflight: null })).toEqual([
      { code: 'preflight-failed', case: 'slowdown-4x' },
    ]);
    expect(gapsOf({ preflight: { controllers: ['cpu', 'memory'], reaped: 'clean' } })).toEqual([
      { code: 'preflight-failed', case: 'slowdown-4x' },
    ]);
    expect(gapsOf({ limits: expectedLimits('normal') })).toEqual([
      { code: 'limits-mismatch', case: 'slowdown-4x', field: 'cpuMax' },
    ]);
    expect(gapsOf({ limits: null })).toEqual([{ code: 'limits-unread', case: 'slowdown-4x' }]);
    expect(codes(gapsOf({ size: 'tiny' }))).toContain('size-mismatch');
    expect(codes(gapsOf({ memoryPeakBytes: 2 ** 31 }))).toEqual(['memory-exceeded']);
    expect(codes(gapsOf({ memoryPeakBytes: 0 }))).toEqual(['memory-exceeded']);
    expect(codes(gapsOf({ memoryPeakBytes: null }))).toEqual(['memory-unread']);
    const oom = { oom: 1, oomKill: 0, max: 0 };
    expect(
      codes(gapsOf({ memoryEvents: { before: { oom: 0, oomKill: 0, max: 0 }, after: oom } }))
    ).toEqual(['memory-events']);
    expect(codes(gapsOf({ memoryEvents: { before: null, after: oom } }))).toEqual([
      'memory-events',
    ]);
    expect(codes(gapsOf({ groupStable: false }))).toEqual(['group-changed']);
    expect(codes(gapsOf({ stopped: { workload: '', op: 'setup' } }))).toEqual(['pass-stopped']);
    for (const close of [null, { residents: 2 }, { residents: 1, heldSlots: 1 }])
      expect(codes(gapsOf({ supervisorClose: close as never }))).toEqual(['supervisor-unclean']);
    for (const bad of [
      { reap: 'dirty' },
      { workerGroupsLeft: 1 },
      { workerGroupsLeft: null },
      { storeRemoved: false },
    ])
      expect(gapsOf(bad)).toEqual([{ code: 'cleanup-failed', case: 'slowdown-4x' }]);
  });

  test('bind the reported work to the closed forms, and the digest across the passes', () => {
    const gapsOf = (sample: (s: OpSample) => OpSample) =>
      checkPass(goodPass('normal', { sample }), { live: true });
    expect(gapsOf((s) => ({ ...s, reported: null }))).toEqual(each('work-unbound', 'normal'));
    for (const k of ['size', 'units', 'results'] as const)
      expect(
        gapsOf((s) => ({ ...s, reported: { ...s.reported!, [k]: s.reported![k] + 1 } }))
      ).toEqual(each('work-unbound', 'normal'));
    expect(
      gapsOf((s) => ({ ...s, expected: { ...s.expected, units: s.expected.units - 1 } }))
    ).toEqual(each('work-unbound', 'normal'));
    expect(gapsOf((s) => ({ ...s, verified: false }))).toEqual(each('work-unverified', 'normal'));
    expect(gapsOf((s) => ({ ...s, workerMicros: null }))).toEqual(each('wall-invalid', 'normal'));
    const moved = goodPass('slowdown-4x', {
      sample: (s, i) => (i === 2 ? { ...s, reported: { ...s.reported!, digest: 1 } } : s),
    });
    const check = checkBenchEvidence(goodEvidence(goodPass('normal'), moved), PINS);
    expect(check.gaps).toEqual([{ code: 'answer-mismatch', field: BENCH_WORKLOADS[2]!.id }]);
    expect(check).toMatchObject({ accepted: false, work: false });
  });

  test('two passes cannot certify the same incorrect result', () => {
    for (const digest of [0, 1, 1000, 9007199254740991]) {
      const sample = (s: OpSample) => ({ ...s, reported: { ...s.reported!, digest } });
      const pair = goodEvidence(
        goodPass('normal', { sample }),
        goodPass('slowdown-4x', { sample })
      );
      const verdict = checkBenchEvidence(pair, PINS);
      expect(verdict.accepted).toBe(false);
      expect(verdict.gaps.filter((g) => g.code === 'answer-mismatch')).toHaveLength(
        BENCH_WORKLOADS.length
      );
    }
  });

  test('check every CPU span: missing, zero, backwards and over the quota bound', () => {
    const gapsOf = (id: CaseId, edits: PassEdits) => checkPass(goodPass(id, edits), { live: true });
    expect(gapsOf('normal', { span: (i, p) => (p === 'op' ? [0, 0, 0] : undefined) })).toEqual(
      each('cpu-zero', 'normal')
    );
    expect(gapsOf('normal', { span: (i, p) => (p === 'win' ? [0, 1, 0] : undefined) })).toEqual(
      each('cpu-zero', 'normal', '/window')
    );
    // The quota bound applies to every span, long or short: 7 of 8 periods over it still fails.
    expect(
      gapsOf('slowdown-4x', { span: (i, p) => (p === 'op' ? [200_001, 7, 7] : undefined) })
    ).toEqual(each('quota-exceeded', 'slowdown-4x'));
    expect(
      gapsOf('slowdown-4x', { span: (i, p) => (p === 'op' ? [200_000, 7, 7] : undefined) })
    ).toEqual([]);
    expect(gapsOf('normal', { span: (i, p) => (p === 'op' ? [1_000, 1, 2] : undefined) })).toEqual(
      each('counter-regression', 'normal')
    );
    const back = gapsOf('normal', {
      sample: (s, i) =>
        i === 0
          ? { ...s, after: { ...s.after!, throttledMicros: s.before!.throttledMicros - 1 } }
          : s,
    });
    expect(back).toEqual([
      { code: 'counter-regression', case: 'normal', field: 'sequence' },
      { code: 'counter-regression', case: 'normal', field: BENCH_WORKLOADS[0]!.id },
    ]);
    // A reading lower than the one before it, across two workloads.
    const reset = gapsOf('normal', {
      sample: (s, i) => (i === 1 ? { ...s, before: { ...s.before!, usageMicros: 0 } } : s),
    });
    expect(codes(reset)).toContain('counter-regression');
    expect(gapsOf('normal', { sample: (s) => ({ ...s, before: null }) })).toEqual(
      each('sample-unread', 'normal')
    );
  });

  test('compare the gate time with the wall time as durations only', () => {
    const gapsOf = (sample: (s: OpSample) => OpSample) =>
      checkPass(goodPass('normal', { sample }), { live: true });
    expect(gapsOf((s) => ({ ...s, workerMicros: 0 }))).toEqual(each('wall-invalid', 'normal'));
    expect(gapsOf((s) => ({ ...s, workerMicros: s.wallMicros + 1_000_000 }))).toEqual(
      each('wall-invalid', 'normal')
    );
    expect(gapsOf((s) => ({ ...s, wallMicros: 1, workerMicros: 190_000 }))).toEqual(
      each('wall-invalid', 'normal')
    );
    // The rounding margin of the two clocks is one microsecond, and not one microsecond more.
    expect(CLOCK_MARGIN_MICROS).toBe(1);
    expect(gapsOf((s) => ({ ...s, workerMicros: s.wallMicros + 2 }))).toEqual(
      each('wall-invalid', 'normal')
    );
    expect(gapsOf((s) => ({ ...s, workerMicros: s.wallMicros + CLOCK_MARGIN_MICROS }))).toEqual([]);
    expect(gapsOf((s) => ({ ...s, workerMicros: s.wallMicros + CLOCK_MARGIN_MICROS + 1 }))).toEqual(
      each('wall-invalid', 'normal')
    );
    expect(gapsOf((s) => ({ ...s, workerMicros: 1 }))).toEqual([]);
  });

  test('accept a short operation that stays inside one period', () => {
    // 20 ms of CPU in 22 ms of wall time, with no period boundary: twenty repeats reach 400 ms.
    expect(windowRepeats(20_000)).toBe(20);
    const fast = goodPass('normal', {
      span: (i, p) => (i === 0 && p === 'op' ? [20_000, 0, 0] : undefined),
      sample: (s, i) =>
        i === 0
          ? {
              ...s,
              wallMicros: 22_000,
              workerMicros: 19_000,
              window: { ...s.window!, repeats: 20 },
            }
          : s,
    });
    const slow = goodPass('slowdown-4x', {
      sample: (s, i) => (i === 0 ? { ...s, window: { ...s.window!, repeats: 20 } } : s),
    });
    expect(checkPass(fast, { live: true })).toEqual([]);
    expect(checkBenchEvidence(goodEvidence(fast, slow), PINS)).toMatchObject({
      accepted: true,
      gaps: [],
    });
    // Zero periods with more CPU than one quota is still over the bound.
    const over = goodPass('normal', {
      span: (i, p) => (i === 0 && p === 'op' ? [100_001, 0, 0] : undefined),
    });
    expect(codes(checkPass(over, { live: true }))).toContain('quota-exceeded');
  });

  test('counts at least one microsecond for each timed repeat', () => {
    const short = goodPass('normal', {
      sample: (s, i) =>
        i === 0 ? { ...s, window: { ...s.window!, wallMicros: s.window!.repeats - 1 } } : s,
    });
    const check = checkBenchEvidence(goodEvidence(short, goodPass('slowdown-4x')), PINS);
    expect(check.accepted).toBe(false);
    expect(codes(check.gaps)).toContain('window-invalid');
  });

  test('bind the extra repeats to the CPU reading at the original estimate', () => {
    // The first operation predicts two repeats. They take 160 ms together, so five are due.
    const normal = goodPass('normal', {
      sample: (s) => {
        const w = s.window!;
        const b = w.before!;
        const atEstimate = { ...b, usageMicros: b.usageMicros + 160_000, periods: b.periods + 2 };
        return { ...s, window: { ...w, atEstimate, repeats: 5 } };
      },
    });
    const slow = goodPass('slowdown-4x', {
      sample: (s) => ({ ...s, window: { ...s.window!, repeats: 5 } }),
    });
    const raw = goodEvidence(normal, slow);
    expect(checkBenchEvidence(raw, PINS).accepted).toBe(true);
    const probe = (atEstimate: unknown) => {
      const samples = normal.samples.map((s) => ({ ...s, window: { ...s.window!, atEstimate } }));
      return codes(
        checkBenchEvidence({ ...raw, passes: [{ ...normal, samples }, slow] }, PINS).gaps
      );
    };
    expect(probe(undefined)).toContain('repeats-mismatch');
    expect(probe({})).toContain('window-invalid');
    expect(probe(stat(0, 0, 0))).toContain('counter-regression');
    expect(probe(stat(310_000, 2, 0))).toContain('quota-exceeded');
    expect(probe(stat(350_000, 4, 0))).toContain('repeats-mismatch');
  });

  test('a short first window cannot silently omit the remaining measurements', () => {
    const short = goodPass('normal', {
      span: (_, p) => (p === 'win' ? [160_000, 2, 0] : undefined),
    });
    expect(checkPass(short, { live: true })).toEqual(each('repeats-mismatch', 'normal'));
  });

  test('derive the window repeats from the normal timed operation', () => {
    const repeats = (n: number) => (s: OpSample) => ({
      ...s,
      window: { ...s.window!, repeats: n },
    });
    const normal16 = goodPass('normal', { sample: repeats(16) });
    expect(checkPass(normal16, { live: true })).toEqual(each('repeats-mismatch', 'normal'));
    const check = checkBenchEvidence(
      goodEvidence(normal16, goodPass('slowdown-4x', { sample: repeats(16) })),
      PINS
    );
    expect(check).toMatchObject({ accepted: false, slowdown: false });
    expect(codes(check.gaps)).toContain('repeats-mismatch');
    // The slowdown pass must repeat the same count as the normal pass.
    expect(
      codes(
        checkBenchEvidence(
          goodEvidence(goodPass('normal'), goodPass('slowdown-4x', { sample: repeats(3) })),
          PINS
        ).gaps
      )
    ).toContain('window-invalid');
  });

  test('require the meter records of every operation, with no drop and no error', () => {
    const good = goodPass('normal').meter!;
    for (const meter of [
      null,
      { ...good, dropped: 1 },
      { ...good, callbackErrors: 1 },
      { ...good, accepted: good.accepted + 1 },
      { ...good, recorded: good.recorded - 1 },
      ...[0, 1, good.accepted - 1, good.accepted + 1, good.accepted * 2].map((total) => ({
        ...good,
        accepted: total,
        recorded: total,
      })),
    ])
      expect(checkPass(goodPass('normal', { pass: { meter } }), { live: true })).toEqual([
        { code: 'meter-incomplete', case: 'normal' },
      ]);
    const raw = goodEvidence();
    const unread = {
      ...raw,
      passes: [{ ...raw.passes[0]!, meter: { accepted: 1 } }, raw.passes[1]],
    };
    expect(codes(checkBenchEvidence(unread, PINS).gaps)).toContain('meter-incomplete');
  });

  test('require the passes in order and a saved verdict equal to the result', () => {
    const good = goodEvidence();
    const reversed = { ...good, passes: [good.passes[1]!, good.passes[0]!] };
    expect(
      codes(
        checkBenchEvidence({ ...reversed, verdicts: evaluateBenchEvidence(reversed, PINS) }, PINS)
          .gaps
      )
    ).toEqual(['pass-order']);
    expect(
      codes(checkBenchEvidence({ ...good, verdicts: { accepted: false } }, PINS).gaps)
    ).toEqual(['verdict-mismatch']);
    const { verdicts: _, ...unsaved } = good;
    expect(checkBenchEvidence(unsaved, PINS)).toMatchObject({
      accepted: false,
      gaps: [{ code: 'verdict-mismatch', field: 'verdicts' }],
    });
    // A saved acceptance of evidence with a gap is refused too.
    const late = goodEvidence(
      goodPass('normal', { sample: (s, i) => (i === 0 ? { ...s, wallMicros: 250_001 } : s) })
    );
    const claimed = { ...late, verdicts: evaluateBenchEvidence(good, PINS) };
    expect(codes(checkBenchEvidence(claimed, PINS).gaps)).toEqual([
      'calibration-over',
      'verdict-mismatch',
    ]);
  });

  test('judge the slowdown on the windows, in raw microseconds', () => {
    const slowWall = (wallMicros: number) =>
      goodPass('slowdown-4x', { sample: (s) => ({ ...s, window: { ...s.window!, wallMicros } }) });
    const normal = goodPass('normal');
    expect(slowdownRatios(normal, slowWall(1_200_000)).gaps).toEqual([]);
    expect(slowdownRatios(normal, slowWall(1_199_999)).gaps).toEqual(
      each('ratio-low', 'slowdown-4x')
    );
    const unthrottled = goodPass('slowdown-4x', {
      span: (i, p) => (p === 'win' ? [200_000, 8, 0] : undefined),
    });
    expect(slowdownRatios(normal, unthrottled).gaps).toEqual(each('not-throttled', 'slowdown-4x'));
    // Throttled periods with no throttled time are not a throttled window.
    const noTime = goodPass('slowdown-4x', {
      sample: (s) => ({
        ...s,
        window: {
          ...s.window!,
          after: { ...s.window!.after!, throttledMicros: s.window!.before!.throttledMicros },
        },
      }),
    });
    expect(slowdownRatios(normal, noTime).gaps).toEqual(each('not-throttled', 'slowdown-4x'));
    const otherRepeats = goodPass('slowdown-4x', {
      sample: (s) => ({ ...s, window: { ...s.window!, repeats: 3 } }),
    });
    expect(slowdownRatios(normal, otherRepeats).gaps).toEqual([
      ...each('window-invalid', 'slowdown-4x'),
      { code: 'slowdown-unjudged', case: 'slowdown-4x' },
    ]);
    // A short normal window decides nothing; when no workload is judged, the verdict is a gap.
    const short = goodPass('normal', {
      span: (i, p) => (p === 'win' ? [99_999, 1, 0] : undefined),
    });
    expect(slowdownRatios(short, goodPass('slowdown-4x')).gaps).toEqual([
      { code: 'slowdown-unjudged', case: 'slowdown-4x' },
    ]);
    const one = goodPass('normal', {
      span: (i, p) => (p === 'win' && i > 0 ? [99_999, 1, 0] : undefined),
    });
    expect(slowdownRatios(one, goodPass('slowdown-4x')).gaps).toEqual([]);
    for (const window of [
      null,
      { repeats: 0, wallMicros: 1, before: stat(0, 0, 0), after: stat(1, 1, 0), confirmed: true },
      { repeats: 81, wallMicros: 1, before: stat(0, 0, 0), after: stat(1, 1, 0), confirmed: true },
    ])
      expect(
        codes(
          checkPass(goodPass('normal', { sample: (s, i) => (i === 0 ? { ...s, window } : s) }), {
            live: true,
          })
        )
      ).toContain('window-invalid');
    expect(
      checkPass(
        goodPass('normal', {
          sample: (s, i) => (i === 0 ? { ...s, window: { ...s.window!, confirmed: false } } : s),
        }),
        { live: true }
      )
    ).toEqual([{ code: 'window-invalid', case: 'normal', field: BENCH_WORKLOADS[0]!.id }]);
  });

  test('judge the calibration target on raw microseconds of every workload', () => {
    const at = (wallMicros: number) =>
      goodPass('normal', { sample: (s, i) => (i === 3 ? { ...s, wallMicros } : s) });
    expect(calibration(at(250_000))).toEqual({ verdict: 'within', micros: 250_000 });
    expect(calibration(at(250_001))).toEqual({ verdict: 'over', micros: 250_001 });
    expect(calibration(at(250_049))).toEqual({ verdict: 'over', micros: 250_049 });
    const missing = { ...goodPass('normal'), samples: goodPass('normal').samples.slice(1) };
    expect(calibration(missing)).toEqual({ verdict: 'absent', micros: null });
    expect(codes(checkBenchEvidence(goodEvidence(at(250_001)), PINS).gaps)).toEqual([
      'calibration-over',
    ]);
  });

  test('accept nothing with other pins, a missing pass, a tiny pass or a malformed field', () => {
    const evidence = goodEvidence();
    const got = (v: unknown, p: unknown = PINS) => new Set(codes(checkBenchEvidence(v, p).gaps));
    expect(got({ ...evidence, schema: 'x' }).has('schema-mismatch')).toBe(true);
    expect(
      got({ ...evidence, profile: { id: PROFILE_ID, sha256: '0'.repeat(64) } }).has(
        'profile-mismatch'
      )
    ).toBe(true);
    expect(got(evidence, { ...PINS, commit: 'd'.repeat(40) }).has('pins-mismatch')).toBe(true);
    expect(got(evidence, { commit: PINS.commit }).has('pins-mismatch')).toBe(true);
    expect(
      got({ ...evidence, pins: { commit: PINS.commit } }, { commit: PINS.commit }).has(
        'pins-mismatch'
      )
    ).toBe(true);
    const onlyNormal = checkBenchEvidence({ ...evidence, passes: [goodPass('normal')] }, PINS);
    expect(onlyNormal).toMatchObject({ accepted: false, work: false, slowdown: false });
    expect(codes(onlyNormal.gaps)).toContain('pass-missing');
    expect(
      got({ ...evidence, passes: [goodPass('normal'), goodPass('normal')] }).has('pass-repeated')
    ).toBe(true);
    expect(got({ ...evidence, passes: [{ case: 'stress' }] }).has('pass-unknown')).toBe(true);
    const bad = { ...goodPass('normal'), memoryPeakBytes: '4096', samples: [{ workload: 7 }] };
    const g = got({ ...evidence, passes: [bad, goodPass('slowdown-4x')] });
    for (const c of ['memory-unread', 'samples-mismatch', 'sample-unread', 'work-unverified'])
      expect(g.has(c as never)).toBe(true);
    expect(got(null).has('schema-mismatch')).toBe(true);
    // A pass at the tiny size with doubles is never live evidence.
    expect(
      codes(
        checkPass(goodPass('normal', { pass: { size: 'tiny' } }), {
          live: true,
          table: DOUBLE_WORKLOADS,
        })
      )
    ).toEqual(expect.arrayContaining(['size-mismatch', 'double-workload']));
  });
});
