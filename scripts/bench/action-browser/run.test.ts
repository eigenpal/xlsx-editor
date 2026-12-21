// The command line of the browser cache calibration: each wrong option stops the command with a
// usage error (exit code 2) before it starts a server or a browser, as `browser-bench.test.ts`
// checks the browser bench. It also checks the parts of the runner that need no browser.

import { describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import { CAPS, CleanupError, withCleanup } from './calibration.ts';
import {
  compareAdvances,
  measurerCacheLimit,
  parseArgs,
  readAllowanceFile,
  reopenCycleSize,
  stopMessage,
} from './run.ts';
import { CalibrationError, failureCode } from './session.ts';

function run(...flags: string[]): { exitCode: number; stderr: string } {
  const out = Bun.spawnSync([process.execPath, join(import.meta.dir, 'run.ts'), ...flags], {
    stdout: 'pipe',
    stderr: 'pipe',
  });
  if (out.exitCode === null) throw new Error(`the run stopped by ${out.signalCode}`);
  return { exitCode: out.exitCode, stderr: out.stderr.toString() };
}

describe('the command line', () => {
  test('refuses values outside the hard caps', () => {
    for (const [flags, message] of [
      [['--length', '7'], '--length takes 8 to 256'],
      [['--entries', '100'], '--entries takes 500 to 9000'],
      [['--entries', '9001'], '--entries takes 500 to 9000'],
      [['--cycles', '99'], '--cycles takes 100 to 300'],
      [['--cycles', '101'], '--cycles takes a multiple of 10'],
      [['--pairs', '1'], '--pairs takes 2 to 6'],
      [['--noise-sessions', '2'], '--noise-sessions takes 3 to 8'],
      [['--bogus'], 'unknown argument: --bogus'],
    ] as const) {
      const r = run(...flags);
      expect(r.exitCode, r.stderr).toBe(2);
      expect(r.stderr).toContain(message);
    }
  }, 60_000);

  test('never replaces a frozen allowance and never mixes a separate run', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-calibration-'));
    try {
      const file = join(dir, 'allowance.json');
      writeFileSync(file, '{}');
      for (const [flags, message] of [
        [['--write-allowance', file], 'a frozen allowance is never replaced'],
        [['--allowance', file, '--write-allowance', join(dir, 'b.json')], 'cannot be combined'],
        [['--allowance', join(dir, 'missing.json')], 'does not exist'],
        [['--allowance', file, '--noise-sessions', '4'], 'does nothing with a frozen'],
        [['--heap-summary', '--cycles', '100'], 'separate run'],
      ] as const) {
        const r = run(...flags);
        expect(r.exitCode, r.stderr).toBe(2);
        expect(r.stderr).toContain(message);
        // A usage error names the option, never the path that the caller gave.
        expect(r.stderr).not.toContain(dir);
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  test('takes the defaults with no option', () => {
    expect(parseArgs([])).toMatchObject({
      length: 32,
      entries: 4_000,
      noiseSessions: 3,
      testPairs: 2,
      cycles: 100,
      json: false,
      heapSummary: false,
    });
  });
});

describe('the runner without a browser', () => {
  test('reads an allowance only from a small regular file', () => {
    const dir = mkdtempSync(join(tmpdir(), 'xlsx-calibration-'));
    try {
      const file = join(dir, 'allowance.json');
      writeFileSync(file, '{"kind":"x"}');
      expect(readAllowanceFile(file)).toEqual({ kind: 'x' });
      const big = join(dir, 'big.json');
      writeFileSync(big, `{"pad":"${'x'.repeat(5000)}"}`);
      const link = join(dir, 'link.json');
      symlinkSync(file, link);
      const folder = join(dir, 'folder');
      mkdirSync(folder);
      const broken = join(dir, 'broken.json');
      writeFileSync(broken, '{');
      for (const bad of [big, link, folder, broken, join(dir, 'missing.json')]) {
        let code = '';
        try {
          readAllowanceFile(bad);
        } catch (error) {
          code = failureCode(error);
        }
        expect(code).toBe('allowance-invalid');
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('reduces a failure to its code, with no message of the browser or the page', () => {
    expect(failureCode(new CalibrationError('page-reloaded'))).toBe('page-reloaded');
    expect(new CalibrationError('page-error').message).toBe('calibration stopped: page-error');
    const timeout = new Error('waiting for http://127.0.0.1:5310/@fs/private/path');
    timeout.name = 'TimeoutError';
    expect(failureCode(timeout)).toBe('step-timeout');
    expect(failureCode(new Error('/private/path/harness.ts:12'))).toBe('internal');
    expect(failureCode('text')).toBe('internal');
  });

  test('reads the limit of the measurer cache from its source', () => {
    expect(measurerCacheLimit()).toBe(20_000);
    expect(measurerCacheLimit('const CACHE_LIMIT = 1_000;')).toBe(1_000);
    expect(() => measurerCacheLimit('const LIMIT = 5;')).toThrow('no CACHE_LIMIT');
  });

  test('compares advances exactly, and one changed value fails', () => {
    const answer = [[0.5, 0.25]];
    expect(compareAdvances('c', answer, [[0.5, 0.25]]).outcome).toBe('pass');
    expect(compareAdvances('c', answer, [[0.5, 0.25 + 1 / 2048]])).toMatchObject({
      outcome: 'fail',
      reason: 'wrong-advance',
    });
    expect(compareAdvances('c', answer, []).outcome).toBe('fail');
  });

  test('expects each reopen cycle to hold every text that it read, up to the limit', () => {
    expect(reopenCycleSize(20_000)).toBe(200);
    expect(reopenCycleSize(100)).toBe(100);
    expect(reopenCycleSize(2)).toBe(2);
  });

  test('takes its caps from the shared caps of the validator', () => {
    const source = readFileSync(join(import.meta.dir, 'run.ts'), 'utf8');
    expect(source).not.toMatch(/const CAPS\b/);
    expect(parseArgs(['--pairs', String(CAPS.testPairs.max)])?.testPairs).toBe(CAPS.testPairs.max);
  });
});

describe('cleanup failures', () => {
  test('a failed cleanup stops the work, after every other cleanup ran', async () => {
    const ran: string[] = [];
    const error = await withCleanup(
      async () => 'value',
      [
        () => void ran.push('a'),
        () => {
          ran.push('b');
          throw new Error('close failed at /private/path');
        },
        () => void ran.push('c'),
      ]
    ).catch((e: unknown) => e);
    expect(ran).toEqual(['a', 'b', 'c']);
    expect(error).toBeInstanceOf(CleanupError);
    expect((error as CleanupError).prior).toBeNull();
    expect(failureCode(error)).toBe('cleanup-failed');
    expect(stopMessage(error)).toBe('calibration stopped: cleanup-failed');
  });

  test('keeps the failure before a failed cleanup, and never hides either', async () => {
    const error = await withCleanup(async () => {
      throw new CalibrationError('page-error');
    }, [
      () => {
        throw new Error('close failed');
      },
    ]).catch((e: unknown) => e);
    expect((error as CleanupError).prior).toBe('page-error');
    expect(stopMessage(error)).toBe('calibration stopped: page-error, then cleanup-failed');
    // A session's own cleanup failure keeps its prior failure through the next cleanup.
    const nested = await withCleanup(async () => {
      throw new CleanupError('watchdog-stopped');
    }, [
      () => {
        throw new Error('close failed');
      },
    ]).catch((e: unknown) => e);
    expect((nested as CleanupError).prior).toBe('watchdog-stopped');
  });

  test('with no cleanup failure, keeps the result or the failure as it is', async () => {
    expect(await withCleanup(async () => 7, [() => undefined])).toBe(7);
    const error = await withCleanup(async () => {
      throw new CalibrationError('step-timeout');
    }, [() => undefined]).catch((e: unknown) => e);
    expect(error).not.toBeInstanceOf(CleanupError);
    expect(failureCode(error)).toBe('step-timeout');
  });

  test('no browser, session or page server close is ignored', () => {
    for (const file of ['run.ts', 'session.ts']) {
      const source = readFileSync(join(import.meta.dir, file), 'utf8');
      expect(source).not.toMatch(/close\(\)\.catch\(/);
    }
  });
});
