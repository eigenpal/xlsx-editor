// Tests of the cleanup of both commands and of the build scans, with injected steps: no build, no
// server and no browser. Each failure must stop the command with its bounded reason, release
// every owner that started, remove every folder and count each release failure. A scan must read
// scripts at any depth, lazy chunks of a demo build and nested files of a package included.

import { afterAll, beforeEach, describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, readdirSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';
import { validateBuildsReport } from './builds-report.ts';
import { inventoryOf, listScripts, SCAN_LIMITS, type Served } from './builds.ts';
import type { BuildsArgs, ResponseArgs } from './cli.ts';
import { markersIn, runBuilds, type BuildsDeps } from './compare-builds.ts';
import type { AdapterName, BuildProfile } from './names.ts';
import { RunStopped, STOP_REASONS, withResources, type Resources } from './resources.ts';
import { runResponse, type ResponseDeps } from './response.ts';
import { closeSession, openSession, send, type BrowserHandle } from './session.ts';

const ROOT = join(import.meta.dir, '../../..');
const SCRATCH = mkdtempSync(join(tmpdir(), 'xlsx-response-cleanup-'));
afterAll(() => rmSync(SCRATCH, { recursive: true, force: true }));
let TMP = '';
let n = 0;
beforeEach(() => {
  TMP = join(SCRATCH, `t${(n += 1)}`);
  mkdirSync(TMP);
});
const left = () => readdirSync(TMP);
const quiet = () => undefined;

const write = (path: string, text: string) => {
  mkdirSync(dirname(path), { recursive: true });
  writeFileSync(path, text);
};

/** A demo build: an entry script, and a lazy chunk four folders deep that holds `lazyText`. */
function fakeBuild(out: string, lazyText: string): void {
  write(join(out, 'index.html'), '<script type="module" src="/assets/index.js"></script>');
  write(join(out, 'assets/index.js'), 'export const entry = 1;');
  write(join(out, 'assets/a/b/c/d/lazy.mjs'), `export const lazy = ${JSON.stringify(lazyText)};`);
}

/** The injected steps, with a record of what started and what was released. */
function harness(
  fail: { build?: number; serve?: number; launch?: boolean; releaseThrows?: boolean } = {}
) {
  const log = { built: 0, served: 0, closed: [] as number[], launched: 0, released: 0 };
  const buildDemo = async (_a: AdapterName, profile: BuildProfile, out: string) => {
    log.built += 1;
    if (log.built === fail.build) throw new Error(`a tool message with ${out}`);
    fakeBuild(out, profile === 'instrumented' ? workCounterNames().join(' ') : 'clean');
  };
  const serveBuild = async (_a: AdapterName, _o: string, port: number): Promise<Served> => {
    log.served += 1;
    if (log.served === fail.serve) throw new Error('port taken at /some/private/path');
    return { url: `http://127.0.0.1:${port}/`, close: async () => void log.closed.push(port) };
  };
  const launch = async (resources: Resources): Promise<BrowserHandle> => {
    log.launched += 1;
    resources.add('browser-process', () => void (log.released += 1));
    if (fail.releaseThrows)
      resources.add('throwing-owner', () => {
        throw new Error('an injected release failure');
      });
    if (fail.launch) throw new Error('no browser at /some/private/path');
    const browser = {
      newContext: async () => {
        throw new Error('no page');
      },
    };
    const watch = { restart: quiet, stop: quiet, peakBytes: () => 0 };
    return {
      browser,
      watch,
      version: '140.0.1',
      pid: 0,
      recordFailure: (f: Parameters<Resources['record']>[0]) => resources.record(f),
    } as unknown as BrowserHandle;
  };
  return { log, buildDemo, serveBuild, launch, portFree: async () => true, tmpRoot: () => TMP };
}

async function stopped(work: Promise<unknown>): Promise<RunStopped> {
  try {
    await work;
  } catch (error) {
    if (error instanceof RunStopped) return error;
    throw error;
  }
  throw new Error('the command did not stop');
}

const expectBounded = (error: RunStopped, reason: string) => {
  expect(error.reason).toBe(reason as (typeof STOP_REASONS)[number]);
  expect(STOP_REASONS).toContain(error.reason);
  expect(error.message).not.toContain('/');
};

const responseArgs: ResponseArgs = {
  command: 'response',
  adapters: ['react'],
  profiles: ['production', 'instrumented'],
  cases: ['input.suffix'],
  samples: 1,
  selfTest: false,
  enforceTiming: false,
  port: 5390,
  json: true,
  evidence: null,
};

describe('response cleanup', () => {
  test('a failed second build closes the first server and removes the folder', async () => {
    const h = harness({ build: 2 });
    const error = await stopped(runResponse(responseArgs, ROOT, quiet, h as ResponseDeps));
    expectBounded(error, 'build-failed');
    expect(h.log.closed).toEqual([5390]);
    expect(error.failures).toHaveLength(0);
    expect(left()).toEqual([]);
  });

  test('a failed serve closes the servers that started', async () => {
    const h = harness({ serve: 2 });
    const error = await stopped(runResponse(responseArgs, ROOT, quiet, h as ResponseDeps));
    expectBounded(error, 'serve-failed');
    expect(h.log.closed).toEqual([5390]);
    expect(left()).toEqual([]);
  });

  test('a failed launch releases its own owners and both servers', async () => {
    const h = harness({ launch: true });
    const error = await stopped(runResponse(responseArgs, ROOT, quiet, h as ResponseDeps));
    expectBounded(error, 'browser-launch-failed');
    expect(h.log.released).toBe(1);
    expect(h.log.closed.sort()).toEqual([5390, 5391]);
    expect(left()).toEqual([]);
  });

  test('a release that throws is counted, and every other owner is still released', async () => {
    const h = harness({ launch: true, releaseThrows: true });
    const error = await stopped(runResponse(responseArgs, ROOT, quiet, h as ResponseDeps));
    expectBounded(error, 'browser-launch-failed');
    expect(error.failures).toEqual([{ owner: 'throwing-owner', reason: 'threw' }]);
    expect(h.log.released).toBe(1);
    expect(h.log.closed).toHaveLength(2);
    expect(left()).toEqual([]);
  });

  test('a page that never opens stops the run after the servers and the browser are released', async () => {
    const h = harness();
    const error = await stopped(runResponse(responseArgs, ROOT, quiet, h as ResponseDeps));
    expectBounded(error, 'reference-failed');
    expect(h.log.released).toBe(1);
    expect(h.log.closed).toHaveLength(2);
    expect(left()).toEqual([]);
  });
});

const buildsArgs: BuildsArgs = {
  command: 'builds',
  adapters: ['react'],
  port: 5390,
  json: true,
  largeRows: 100,
  cycles: 1,
};

function buildsDeps(h: ReturnType<typeof harness>): BuildsDeps {
  return {
    ...h,
    freshPackageMarkers: async () => ({
      files: 3,
      counterNames: [],
      sensitive: true,
      complete: true,
      outcome: 'clean',
    }),
    runtimeOf: async (_launch, o) => ({
      browser: '140.0.1',
      failures: [],
      record: {
        adapter: o.adapter,
        profile: o.profile,
        openMs: 10,
        cycleScriptMs: null,
        cycleTaskMs: null,
        heapAfterOpenBytes: null,
        peakMiB: 0,
        pageErrors: 0,
        shapeVerified: false,
        cycles: [],
        allowanceBytes: 16 * 1024 * 1024,
        sensitive: false,
        outcome: 'gap',
      },
    }),
  };
}

describe('builds cleanup', () => {
  test('a failed second build closes the first server and removes the folder', async () => {
    const h = harness({ build: 2 });
    const error = await stopped(runBuilds(buildsArgs, ROOT, quiet, buildsDeps(h)));
    expectBounded(error, 'build-failed');
    expect(h.log.closed).toEqual([5390]);
    expect(left()).toEqual([]);
  });

  test('a failed serve stops with its reason and removes the folder', async () => {
    const h = harness({ serve: 1 });
    const error = await stopped(runBuilds(buildsArgs, ROOT, quiet, buildsDeps(h)));
    expectBounded(error, 'serve-failed');
    expect(h.log.closed).toEqual([]);
    expect(left()).toEqual([]);
  });

  test('a run with missing readings gives a valid report that fails, with every owner released', async () => {
    const h = harness();
    const report = await runBuilds(buildsArgs, ROOT, quiet, buildsDeps(h));
    expect(validateBuildsReport(structuredClone(report))).toBeNull();
    expect(report.outcome).toBe('fail');
    expect(report.runtime.every((r) => r.outcome === 'gap')).toBe(true);
    expect(report.retainControl.every((c) => c.outcome === 'missed')).toBe(true);
    // The production build has no counter name in its deep lazy chunk; the instrumented has all.
    expect(report.markers).toEqual([
      { adapter: 'react', productionClean: true, sensitive: true, outcome: 'pass' },
    ]);
    expect(report.builds.every((b) => b.lazyScripts === 1 && b.complete)).toBe(true);
    // Each failed set-up stage stopped with its own reason and released what it started.
    const stages = Object.fromEntries(report.failedSetup.map((s) => [s.stage, s]));
    expect(stages['build-failure']).toMatchObject({ reason: 'build-failed', folderGone: true });
    expect(stages['page-open-failure']).toMatchObject({
      reason: 'page-open-failed',
      outcome: 'pass',
    });
    // The injected browser cannot open a page, so the release stage cannot pass.
    expect(stages['release-throws']).toMatchObject({
      reason: 'page-open-failed',
      reportedFailures: 1,
      outcome: 'fail',
    });
    expect(h.log.closed.length).toBe(h.log.served);
    expect(report.cleanup).toEqual({ failures: 0, portsFree: true, foldersLeft: 0 });
    expect(left()).toEqual([]);
  });
});

describe('build scans', () => {
  test('a production demo build with a counter name in a deep lazy chunk is a leak', () => {
    const out = join(TMP, 'demo');
    fakeBuild(out, workCounterNames()[0]!);
    const inv = inventoryOf(out);
    expect(inv.complete).toBe(true);
    expect(inv.scripts.map((s) => [s.file, s.lazy])).toEqual([
      ['assets/a/b/c/d/lazy.mjs', true],
      ['assets/index.js', false],
    ]);
    expect(inv.counterNames).toEqual([workCounterNames()[0]!]);
  });

  test('a package scan reads nested and module scripts at any depth', () => {
    const dist = join(TMP, 'dist');
    write(join(dist, 'index.js'), 'export {};');
    write(join(dist, 'chunks/x/y/deep.cjs'), workCounterNames()[1]!);
    write(join(dist, 'chunks/z.mjs'), 'export {};');
    write(join(dist, 'types.d.ts'), workCounterNames()[2]!);
    expect(markersIn(dist)).toEqual({ files: 3, found: [workCounterNames()[1]!], complete: true });
  });

  test('a link, a folder past the depth bound or a missing folder makes the scan incomplete', () => {
    const linked = join(TMP, 'linked');
    write(join(linked, 'a.js'), '');
    symlinkSync(join(TMP), join(linked, 'up'));
    expect(listScripts(linked).complete).toBe(false);
    const deep = join(
      TMP,
      'deep',
      ...Array.from({ length: SCAN_LIMITS.depth + 2 }, (_, i) => `d${i}`)
    );
    write(join(deep, 'a.js'), '');
    expect(listScripts(join(TMP, 'deep')).complete).toBe(false);
    expect(listScripts(join(TMP, 'missing'))).toEqual({ files: [], complete: false });
  });
});

describe('page cleanup and key acknowledgements', () => {
  /** A page whose context close fails, and whose keyup commands fail when `upFails`. */
  function fakeHandle(resources: Resources, upFails: boolean) {
    const log = { keys: 0, closes: 0 };
    const cdp = {
      send: async (op: string, args?: { type?: string }) => {
        if (op !== 'Input.dispatchKeyEvent') return;
        log.keys += 1;
        if (upFails && args?.type === 'keyUp') throw new Error('key release failed');
      },
    };
    const page = { on: quiet, goto: quiet, waitForFunction: quiet, evaluate: quiet };
    const context = {
      route: quiet,
      newPage: () => page,
      newCDPSession: () => cdp,
      close: async () => {
        log.closes += 1;
        throw new Error('close failed');
      },
    };
    const handle = {
      browser: { newContext: () => context },
      recordFailure: (f: Parameters<Resources['record']>[0]) => resources.record(f),
    } as unknown as BrowserHandle;
    return { log, handle };
  }

  test('a key whose keyup fails is not acknowledged; a clean key is', async () => {
    await withResources(async (resources) => {
      for (const upFails of [true, false]) {
        const { handle } = fakeHandle(resources, upFails);
        const session = await openSession(handle, {
          url: 'http://127.0.0.1:5390/',
          workbook: new Uint8Array(),
        });
        for (const step of [
          { kind: 'char', char: 'X' },
          { kind: 'key', key: 'Enter' },
        ] as const) {
          const acked = await send(session, step, { x: 0, y: 0 }).acked;
          if (upFails) expect(acked).toBeNull();
          else expect(typeof acked).toBe('number');
        }
        await closeSession(handle, session);
      }
    });
  });

  test('a failed page close is counted, in the scope and through a registered close', async () => {
    const early = await withResources(async (resources) => {
      const { handle } = fakeHandle(resources, false);
      const session = await openSession(handle, {
        url: 'http://127.0.0.1:5390/',
        workbook: new Uint8Array(),
      });
      await closeSession(handle, session);
    });
    expect(early.failures).toEqual([{ owner: 'page-context', reason: 'threw' }]);
    const registered = await withResources(async (resources) => {
      const { handle } = fakeHandle(resources, false);
      const session = await openSession(handle, {
        url: 'http://127.0.0.1:5390/',
        workbook: new Uint8Array(),
      });
      resources.add('session', session.close);
    });
    expect(registered.failures).toEqual([{ owner: 'session', reason: 'threw' }]);
  });
});
