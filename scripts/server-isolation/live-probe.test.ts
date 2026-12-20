// The pure parts of the live probe (server-workbook-calculation, task 1.3). Test-only. Nothing
// here starts a worker, a unit or a container: it parses arguments, builds command lines and
// reads result files in a new directory under the system temporary directory.
import { describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  MAX_RESULTS_BYTES,
  PROBE_CASES,
  PROBE_NAMESPACE,
  checkResults,
  parseLiveArgs,
  readResults,
  supervisorCommand,
} from './live-probe';

const SHA = 'a'.repeat(64);
function measured(counted: boolean) {
  const operations = counted ? 7 : 6;
  const records = counted ? 24 : 12;
  return {
    meter: { accepted: records, dropped: 0, callbackErrors: 0 },
    diagnostics: {
      pass: true,
      complete: true,
      declassified: true,
      findings: [],
      failedRules: [],
      unavailableRules: [],
      unsupported: [],
      projections: { isolation: 'complete', supervisor: 'complete' },
      unavailableCounters: 0,
      records: 80,
      lostEvents: 0,
      refusedRecords: 0,
      peakRetainedBytes: 20000,
      supervisorEvents: 23,
      residencyEvents: 9,
      unreadableEvents: 0,
      overflow: 0,
      operationsTraced: operations,
      operationsCounted: operations,
      elapsedRecords: operations,
      memoryPeakMaxBytes: 16384,
      workerRecords: records,
      workerRefused: 0,
      workerDropped: 0,
      workerImagesRefused: 0,
      workerElapsedMeasured: operations,
      workerElapsedUnavailable: 0,
      workerInterrupted: 0,
      workerWorkUnits: counted ? 100_000 : 0,
      exportBytes: 18000,
    },
  };
}

const rows = (names: readonly string[], fail: readonly string[] = []) =>
  names.map((c) => ({
    case: c,
    pass: !fail.includes(c),
    detail: 1,
    ...(c === 'ordered cleanup' ? measured(names.includes('counted work')) : {}),
  }));

function withDir(fn: (dir: string) => void): void {
  const base = mkdtempSync(join(tmpdir(), 'isolation-probe-'));
  try {
    const run = join(base, 'xisoabc123');
    mkdirSync(run);
    fn(run);
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
}

describe('live probe arguments', () => {
  test('parse strictly, with the test payload as default', () => {
    const base = ['--seccomp', '/pin/profile.json', '--seccomp-sha256', SHA];
    const plain = parseLiveArgs(base);
    expect(plain.ok && plain.value).toEqual({
      seccomp: '/pin/profile.json',
      seccompSha256: SHA,
      payload: 'test',
    });
    for (const p of ['echo', 'synthetic'] as const) {
      const r = parseLiveArgs([...base, '--payload', p]);
      expect(r.ok && r.value.payload).toBe(p);
    }
    expect(parseLiveArgs([...base, '--payload', '../x'])).toEqual({
      ok: false,
      reason: 'payload-unknown',
    });
    for (const bad of [
      [],
      ['--seccomp', '/pin/profile.json'],
      ['--seccomp', '/pin/profile.json', '--seccomp-sha256', 'XYZ'],
      [...base, '--payload'],
      [...base, '--payload', 'echo', '--payload', 'echo'],
      [...base, '--other', 'x'],
      ['--seccomp', '--seccomp-sha256', SHA],
    ])
      expect(parseLiveArgs(bad).ok).toBe(false);
  });

  test('build the supervisor command of each payload from run paths only', () => {
    const files = {
      node: '/opt/node',
      probe: '/run/b/probe.mjs',
      config: '/run/s/config.json',
      store: '/run/s/store.bin',
      results: '/run/results.json',
    };
    expect(supervisorCommand('test', files)).toEqual([
      '/opt/node',
      '/run/b/probe.mjs',
      '/run/s/config.json',
      '/run/results.json',
    ]);
    expect(supervisorCommand('echo', files)).toEqual([
      '/opt/node',
      '/run/b/probe.mjs',
      '/run/s/config.json',
      '/run/s/store.bin',
      '/run/results.json',
      '--payload',
      'echo',
    ]);
    expect(supervisorCommand('synthetic', files).slice(-2)).toEqual(['--payload', 'synthetic']);
  });

  test('accept only fresh probe namespaces', () => {
    expect(PROBE_NAMESPACE.test('xiso1a2b3c')).toBe(true);
    for (const ns of ['xiso', 'xiso1a2b3', 'xiso1a2b3cd', 'XISO1a2b3c', 'tst', 'xiso1a2b3/'])
      expect(PROBE_NAMESPACE.test(ns)).toBe(false);
  });
});

describe('live probe results', () => {
  test('have the expected cases for every payload', () => {
    expect(PROBE_CASES.test).toHaveLength(21);
    expect(PROBE_CASES.echo).toHaveLength(9);
    expect(PROBE_CASES.synthetic).toHaveLength(10);
    expect(PROBE_CASES.echo[5]).toBe('unsupported compute');
    expect(PROBE_CASES.synthetic[5]).toBe('counted work');
    expect(PROBE_CASES.synthetic[6]).toBe('cancellation');
    for (const p of ['test', 'echo', 'synthetic'] as const)
      expect(new Set(PROBE_CASES[p]).size).toBe(PROBE_CASES[p].length);
  });

  test('pass only with exactly the expected cases, in order, each passed', () => {
    for (const p of ['test', 'echo', 'synthetic'] as const)
      expect(checkResults(rows(PROBE_CASES[p]), p)).toMatchObject({ ok: true, reason: null });
    const echo = PROBE_CASES.echo;
    expect(checkResults(rows(echo, ['tiny echo']), 'echo')).toMatchObject({
      ok: false,
      reason: 'case-failed',
      passed: 8,
      total: 9,
    });
    const mismatches = [
      echo.slice(1),
      [...echo, 'harness'],
      [echo[1], echo[0], ...echo.slice(2)],
      [...echo.slice(0, 8), echo[7]],
      PROBE_CASES.synthetic,
    ];
    for (const names of mismatches)
      expect(checkResults(rows(names), 'echo').reason).toBe('cases-mismatch');
    expect(checkResults(rows(PROBE_CASES.echo), 'test').reason).toBe('cases-mismatch');
    expect(checkResults([], 'synthetic').ok).toBe(false);
  });

  test('requires measured work, matching receipts and lossless bounded evidence', () => {
    for (const payload of ['echo', 'synthetic'] as const) {
      const expected = rows(PROBE_CASES[payload]);
      const { diagnostics, meter } = measured(payload === 'synthetic');
      const check = (changed: unknown, counts: unknown = meter) => {
        const last = { ...expected.at(-1)!, diagnostics: changed, meter: counts };
        expect(checkResults([...expected.slice(0, -1), last], payload)).toMatchObject({
          ok: false,
          reason: 'diagnostics-incomplete',
          passed: expected.length,
        });
      };
      for (const bad of [false, null, undefined, {}, [], { pass: true }]) check(bad);
      for (const patch of [
        { pass: false },
        { complete: false },
        { declassified: false },
        { lostEvents: 1 },
        { overflow: 1 },
        { workerWorkUnits: 1 },
        { workerElapsedMeasured: 0 },
        { workerInterrupted: 1 },
        { workerInterrupted: undefined },
        { workerRecords: 0 },
        { residencyEvents: 0 },
        { residencyEvents: 9000 },
        { supervisorEvents: 1 },
        { supervisorEvents: 2 * diagnostics.operationsTraced - 1 },
        {
          records:
            diagnostics.supervisorEvents + diagnostics.residencyEvents + diagnostics.workerRecords,
        },
        {
          records:
            diagnostics.supervisorEvents +
            diagnostics.residencyEvents +
            diagnostics.workerRecords +
            diagnostics.elapsedRecords -
            1,
        },
        { records: diagnostics.supervisorEvents + diagnostics.workerRecords },
        { unsupported: ['elapsed-unavailable'] },
        { memoryPeakMaxBytes: null },
        { operationsCounted: 0 },
        { workerDropped: 1 },
        { workerImagesRefused: 1 },
        { exportBytes: 65537 },
        { peakRetainedBytes: 1048577 },
        { extra: 1 },
        { unavailableCounters: 1 },
        { unreadableEvents: 1 },
      ])
        check({ ...diagnostics, ...patch });
      for (const bad of [
        null,
        { ...meter, dropped: 1 },
        { ...meter, accepted: 0 },
        { ...meter, callbackErrors: 1 },
        { ...meter, unknown: 1 },
      ])
        check(diagnostics, bad);
    }
  });

  test('the result reader exports only known cases, counters and checked summaries', () => {
    withDir((run) => {
      const file = join(run, 'results.json');
      const marker = 'unlisted detail';
      const probe = (input: unknown) => {
        writeFileSync(file, JSON.stringify(input));
        const result = readResults(file, run);
        expect(JSON.stringify(result)).not.toContain(marker);
        return result;
      };
      for (const payload of ['test', 'echo', 'synthetic'] as const) {
        const input = rows(PROBE_CASES[payload]);
        const ok = probe(input.map((row) => ({ ...row, detail: marker, cpuMicros: 36 })));
        expect(ok.ok && checkResults(ok.rows, payload).ok).toBe(true);
        expect(ok.ok && ok.rows[0]).toMatchObject({ cpuMicros: 36 });
        const bad = { ok: false, reason: 'malformed' } as const;
        expect(probe([{ case: marker, pass: true }])).toEqual(bad);
        expect(probe([{ ...input[0], meter: { raw: marker } }])).toEqual(bad);
        if (payload === 'test') continue;
        const last = input.at(-1)!;
        for (const key of ['meter', 'diagnostics'] as const) {
          expect(
            probe([...input.slice(0, -1), { ...last, [key]: { ...last[key], unknown: marker } }])
          ).toEqual(bad);
        }
      }
    });
  });

  test('read a bounded regular file directly in the run directory', () => {
    withDir((run) => {
      const file = join(run, 'results.json');
      writeFileSync(file, JSON.stringify(rows(PROBE_CASES.synthetic)));
      const r = readResults(file, run);
      expect(r.ok && checkResults(r.rows, 'synthetic').ok).toBe(true);

      expect(readResults(join(run, 'absent.json'), run)).toEqual({ ok: false, reason: 'missing' });
      expect(readResults(join(run, 'sub', 'results.json'), run)).toEqual({
        ok: false,
        reason: 'outside-run',
      });
      expect(readResults(file, join(run, 'other'))).toEqual({ ok: false, reason: 'outside-run' });

      const link = join(run, 'link.json');
      symlinkSync(file, link);
      expect(readResults(link, run)).toEqual({ ok: false, reason: 'not-regular' });
      const linkedRun = `${run}-link`;
      symlinkSync(run, linkedRun);
      expect(readResults(join(linkedRun, 'results.json'), linkedRun)).toEqual({
        ok: false,
        reason: 'outside-run',
      });
      rmSync(linkedRun);

      mkdirSync(join(run, 'dir.json'));
      expect(readResults(join(run, 'dir.json'), run)).toEqual({
        ok: false,
        reason: 'not-regular',
      });

      const big = join(run, 'big.json');
      writeFileSync(big, ' '.repeat(MAX_RESULTS_BYTES + 1));
      expect(readResults(big, run)).toEqual({ ok: false, reason: 'too-large' });

      const malformed: unknown[] = [
        '{',
        '{}',
        '[1]',
        '[null]',
        '[[]]',
        JSON.stringify([{ case: 'x' }]),
        JSON.stringify([{ case: 'x', pass: 'yes' }]),
        JSON.stringify([{ case: 'x'.repeat(97), pass: true }]),
        JSON.stringify(Array.from({ length: 65 }, () => ({ case: 'x', pass: true }))),
      ];
      malformed.forEach((text, i) => {
        const f = join(run, `bad${i}.json`);
        writeFileSync(f, String(text));
        expect(readResults(f, run)).toEqual({ ok: false, reason: 'malformed' });
      });
    });
  });
});
