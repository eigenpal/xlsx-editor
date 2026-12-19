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
const rows = (names: readonly string[], fail: readonly string[] = []) =>
  names.map((c) => ({ case: c, pass: !fail.includes(c), detail: 1 }));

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
  test('have 21 test cases and 9 for each resident payload', () => {
    expect(PROBE_CASES.test).toHaveLength(21);
    expect(PROBE_CASES.echo).toHaveLength(9);
    expect(PROBE_CASES.synthetic).toHaveLength(9);
    expect(PROBE_CASES.echo[5]).toBe('unsupported compute');
    expect(PROBE_CASES.synthetic[5]).toBe('cancellation');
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
