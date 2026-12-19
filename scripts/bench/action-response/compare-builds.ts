// The `builds` command (change `workbook-action-performance`, task 5.7, and diagnostics.md,
// "Evidence boundaries"): compare the production and instrumented builds of each adapter demo.
// 1. The core package, built from the current sources into a temporary folder, must hold no work
//    counter name in any script at any depth; the same build with the counters kept must hold
//    all of them. The existing `packages/core/dist` is read for information only.
// 2. Script bytes, initial and lazy, and the counter names of each demo build, in every script
//    at any depth, lazy chunks included. The production build must hold none; the instrumented
//    build must hold every name, which proves that the search can find them.
// 3. In a new browser for each build: the open time, script and task time, the heap after the
//    open, and the process peak. Then for each cycle the large workbook opens and shows its last
//    cell, and the small workbook replaces it and shows its own cell. The retained heap after
//    each release must stay within a fixed allowance of the heap before the first large open,
//    and the large open must exceed that allowance, so the check can see a leak of that size. A
//    reading that the browser does not give is null and a gap, never zero.
// 4. Failed set-up: a taken port, a failed build, a page that never shows its workbook and a
//    release step that throws. Each must stop with its own bounded reason, and every other owner
//    must still be released.
// Timing values are advisory. The counter, cleanup and set-up checks are exact. Every server,
// browser and folder is registered in a resource scope (`withResources`) that releases it in all
// paths; a failure stops the command with a bounded reason and the count of release failures.
//
// No ECMA-376 subclause applies here; `fixture.ts` cites the generated content.

import {
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { CDPSession } from '@playwright/test';
import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';
import {
  buildsOutcome,
  BUILDS_SCHEMA,
  BUILDS_VERSION,
  freshPackageOutcome,
  markersOf,
  packagesOutcome,
  retainOutcome,
  RETAINED_ALLOWANCE_BYTES,
  runtimeVerdict,
  setupOutcome,
  SETUP_STAGES,
  validateBuildsReport,
  type BuildRecord,
  type BuildsReport,
  type CycleRecord,
  type RuntimeRecord,
} from './builds-report.ts';
import { buildDemo, inventoryOf, listScripts, portFree, serveBuild } from './builds.ts';
import type { BuildsArgs } from './cli.ts';
import { largeWorkbook, responseWorkbook, SUFFIX_TEXT } from './fixture.ts';
import { PROFILES, type AdapterName, type BuildProfile } from './names.ts';
import {
  RunStopped,
  step,
  withResources,
  type ReleaseFailure,
  type Resources,
  type StopReason,
} from './resources.ts';
import { revisionOf } from './response.ts';
import {
  goTo,
  launch,
  openSession,
  readFacts,
  type BrowserHandle,
  type Session,
} from './session.ts';

export { RETAINED_ALLOWANCE_BYTES, SETUP_STAGES, type BuildsReport } from './builds-report.ts';

/** The columns of the large workbook. Its last cell is in column J. */
const LARGE_COLS = 10;

/** The time a large open may take. */
const LARGE_OPEN_MS = 120_000;

type Log = (line: string) => void;

/** The steps that start owners: replaced by tests to inject failures with no build or browser. */
export interface BuildsDeps {
  readonly buildDemo: typeof buildDemo;
  readonly serveBuild: typeof serveBuild;
  readonly launch: typeof launch;
  readonly portFree: typeof portFree;
  readonly freshPackageMarkers: typeof freshPackageMarkers;
  readonly runtimeOf: typeof runtimeOf;
  readonly tmpRoot: () => string;
}

/** The newest modification time of the files under `dir`, at most 4 levels deep. */
function newest(dir: string, suffix: RegExp, depth = 0): number {
  if (!existsSync(dir) || depth > 4) return 0;
  let max = 0;
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (entry.isSymbolicLink() || entry.name === '__tests__') continue;
    const path = join(dir, entry.name);
    if (entry.isDirectory()) max = Math.max(max, newest(path, suffix, depth + 1));
    else if (suffix.test(entry.name)) max = Math.max(max, statSync(path).mtimeMs);
  }
  return max;
}

/**
 * The script files of a package build folder at any depth (`listScripts`), and the counter names
 * that they hold. `complete` is false when the scan met a link or passed its bounds.
 */
export function markersIn(dist: string): { files: number; found: string[]; complete: boolean } {
  const scan = listScripts(dist);
  const names = workCounterNames();
  const found = new Set<string>();
  for (const file of scan.files) {
    const text = readFileSync(file, 'utf8');
    for (const name of names) if (text.includes(name)) found.add(name);
  }
  return { files: scan.files.length, found: [...found].sort(), complete: scan.complete };
}

/** Builds the core package into `outDir` in a child process. True when the build succeeded. */
async function buildPackage(outDir: string, mode: 'shipping' | 'instrumented'): Promise<boolean> {
  const child = Bun.spawn(
    [process.execPath, join(import.meta.dir, 'package-child.ts'), outDir, mode],
    {
      stdout: 'ignore',
      stderr: 'ignore',
    }
  );
  const timer = setTimeout(() => child.kill('SIGKILL'), 180_000);
  const code = await child.exited;
  clearTimeout(timer);
  return code === 0;
}

/**
 * Builds the core package from the current sources under `folder` and reads its counter names.
 * `complete` is true only when both builds finished and both scans were complete.
 */
export async function freshPackageMarkers(folder: string): Promise<BuildsReport['freshPackage']> {
  const shippingDir = join(folder, 'core-shipping');
  const controlDir = join(folder, 'core-instrumented');
  const built =
    (await buildPackage(shippingDir, 'shipping')) &&
    (await buildPackage(controlDir, 'instrumented'));
  const shipping = markersIn(shippingDir);
  const control = markersIn(controlDir);
  const record = {
    files: shipping.files,
    counterNames: shipping.found,
    sensitive: control.files > 0 && control.found.length === workCounterNames().length,
    complete: built && shipping.complete && control.complete,
  };
  return { ...record, outcome: freshPackageOutcome(record) };
}

/** The counter names in the built core package, read only. */
export function packageMarkers(root: string): BuildsReport['packages'] {
  const dist = join(root, 'packages/core/dist');
  const { files, found, complete } = markersIn(dist);
  const stale =
    files > 0 &&
    newest(join(root, 'packages/core/src'), /\.ts$/) > newest(dist, /\.(?:js|mjs|cjs)$/);
  const record = { files, counterNames: found, stale, complete };
  return { ...record, outcome: packagesOutcome(record) };
}

/** The heap after a full collection, or null when the browser does not give both sizes. */
async function heapAfterGc(cdp: CDPSession): Promise<number | null> {
  for (let i = 0; i < 3; i += 1) await cdp.send('HeapProfiler.collectGarbage');
  const usage = (await cdp.send('Runtime.getHeapUsage')) as {
    usedSize?: number;
    backingStorageSize?: number;
  };
  const { usedSize, backingStorageSize } = usage;
  if (!Number.isFinite(usedSize) || !Number.isFinite(backingStorageSize)) return null;
  return usedSize! + backingStorageSize!;
}

async function metrics(cdp: CDPSession): Promise<ReadonlyMap<string, number>> {
  const { metrics: list } = (await cdp.send('Performance.getMetrics')) as {
    metrics: { name: string; value: number }[];
  };
  return new Map(list.filter((m) => Number.isFinite(m.value)).map((m) => [m.name, m.value]));
}

const roundOrNull = (v: number | undefined, scale = 1): number | null =>
  v === undefined ? null : Math.round(v * scale);

/** Opens `bytes` through the demo's file input as `name.xlsx` and waits until the top bar names it. */
async function openFile(
  session: Session,
  name: string,
  bytes: Uint8Array,
  ms: number
): Promise<void> {
  await session.page
    .locator('input[type=file]')
    .first()
    .setInputFiles({
      name: `${name}.xlsx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: Buffer.from(bytes),
    });
  await session.page.waitForFunction(
    (n) =>
      (document.querySelector('.demo-topbar .demo-file__name') as HTMLInputElement | null)
        ?.value === n &&
      document.querySelector('[role=grid]')?.getAttribute('aria-label') === 'Worksheet Response',
    name,
    { timeout: ms, polling: 20 }
  );
}

/** The value of the last cell of the large workbook: `fixture.ts` gives `(r * 31 + x * 7) % 1000`. */
export const lastLargeCell = (rows: number): { ref: string; value: string } => ({
  ref: `${String.fromCharCode(64 + LARGE_COLS)}${rows}`,
  value: String((rows * 31 + (LARGE_COLS - 1) * 7) % 1000),
});

/** Whether the active workbook shows `value` at `ref` in the formula bar. */
async function shows(session: Session, ref: string, value: string): Promise<boolean> {
  try {
    await goTo(session, ref);
    return (await readFacts(session)).formulaValue === value;
  } catch {
    return false;
  }
}

/** The options of one runtime measurement. */
export interface RuntimeOptions {
  readonly adapter: AdapterName;
  readonly profile: BuildProfile;
  readonly url: string;
  readonly largeRows: number;
  readonly cycles: number;
  readonly large: Uint8Array;
  readonly log: Log;
  /** The negative control: bytes that the page keeps after each large open. */
  readonly retainBytes?: number;
}

/** One runtime measurement in its own browser, with the release failures of its scope. */
export async function runtimeOf(
  launchBrowser: typeof launch,
  o: RuntimeOptions
): Promise<{ record: RuntimeRecord; browser: string; failures: readonly ReleaseFailure[] }> {
  const { value, failures } = await withResources(async (resources) => {
    const handle: BrowserHandle = await step('browser-launch-failed', () =>
      launchBrowser(resources)
    );
    const started = performance.now();
    const session = await step('page-open-failed', () =>
      openSession(handle, { url: o.url, workbook: responseWorkbook(), retainBytes: o.retainBytes })
    );
    resources.add('session', session.close);
    const openMs = performance.now() - started;
    return step('measure-failed', async () => {
      // The script and task time of the open and release cycles, from here to the last cycle.
      await session.cdp.send('Performance.enable');
      const baseline = await heapAfterGc(session.cdp);
      const last = lastLargeCell(o.largeRows);
      const cycles: CycleRecord[] = [];
      let shapeVerified = true;
      for (let k = 0; k < o.cycles; k += 1) {
        handle.watch.restart();
        o.log(
          `builds ${o.adapter} ${o.profile} cycle ${k + 1}/${o.cycles}${o.retainBytes ? ' (retained buffer control)' : ''}`
        );
        await openFile(session, `large-${k}`, o.large, LARGE_OPEN_MS);
        // The large workbook is really open with all its rows and columns: its last cell shows.
        shapeVerified &&= await shows(session, last.ref, last.value);
        const largeHeapBytes = await heapAfterGc(session.cdp);
        await openFile(session, `small-${k}`, responseWorkbook(), LARGE_OPEN_MS);
        // The small workbook replaced it: its own text shows again.
        shapeVerified &&= await shows(session, 'B2', SUFFIX_TEXT);
        const releasedHeapBytes = await heapAfterGc(session.cdp);
        const after = await metrics(session.cdp);
        cycles.push({
          largeHeapBytes,
          releasedHeapBytes,
          nodes: roundOrNull(after.get('Nodes')),
          listeners: roundOrNull(after.get('JSEventListeners')),
        });
      }
      const m = await metrics(session.cdp);
      const reading = {
        adapter: o.adapter,
        profile: o.profile,
        openMs: Math.round(openMs),
        cycleScriptMs: roundOrNull(m.get('ScriptDuration'), 1000),
        cycleTaskMs: roundOrNull(m.get('TaskDuration'), 1000),
        heapAfterOpenBytes: baseline,
        peakMiB: Math.round(handle.watch.peakBytes() / 1048576),
        pageErrors: session.errors(),
        shapeVerified,
        cycles,
        allowanceBytes: RETAINED_ALLOWANCE_BYTES,
      };
      return {
        record: { ...reading, ...runtimeVerdict(reading, o.cycles) },
        browser: handle.version,
      };
    });
  });
  return { ...value, failures };
}

const alive = (pid: number): boolean => {
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
};

/** A release that runs its work once, so an owner may be released early and again at the end. */
const once = (release: () => Promise<void>): (() => Promise<void>) => {
  let done: Promise<void> | null = null;
  return () => (done ??= release());
};

/** Takes `port` with a plain server, or fails: the taken-port stage needs its own blocker. */
function block(port: number, resources: Resources): Promise<void> {
  const blocker = createServer();
  return new Promise<void>((resolve, reject) => {
    blocker.once('error', reject);
    blocker.listen(port, '127.0.0.1', () => {
      resources.add('blocker', () => new Promise<void>((done) => blocker.close(() => done())));
      resolve();
    });
  });
}

/**
 * The failed set-up checks. Each stage runs in its own resource scope, must stop with the reason
 * of `SETUP_EXPECTED`, and must release everything it started, also after the failure.
 */
async function failedSetup(
  deps: BuildsDeps,
  port: number,
  builtDir: string,
  adapter: AdapterName,
  log: Log
): Promise<BuildsReport['failedSetup'][number][]> {
  const out: BuildsReport['failedSetup'][number][] = [];
  for (const stage of SETUP_STAGES) {
    log(`failed set-up ${stage}`);
    let folder: string | null = null;
    let pid = 0;
    let reason: StopReason | null = null;
    let failures: readonly ReleaseFailure[] = [];
    try {
      const scope = await withResources(async (resources) => {
        const own = mkdtempSync(join(deps.tmpRoot(), 'xlsx-response-setup-'));
        folder = own;
        resources.add('folder', () => rmSync(own, { recursive: true, force: true }));
        if (stage === 'port-taken') {
          // A blocker that cannot listen fails with no step reason, so the stage fails too.
          await block(port, resources);
          const served = await step('serve-failed', () => deps.serveBuild(adapter, builtDir, port));
          resources.add('server', served.close);
        } else if (stage === 'build-failure') {
          // An output path under a file cannot be a folder: the build must fail.
          const file = join(own, 'file');
          writeFileSync(file, '');
          await step('build-failed', () =>
            deps.buildDemo(adapter, 'production', join(file, 'out'))
          );
        } else {
          const served = await step('serve-failed', () => deps.serveBuild(adapter, builtDir, port));
          resources.add('server', served.close);
          const handle = await step('browser-launch-failed', () => deps.launch(resources));
          pid = handle.pid;
          if (stage === 'release-throws') {
            resources.add('throwing-owner', () => {
              throw new Error('an injected release failure');
            });
            const session = await step('page-open-failed', () =>
              openSession(handle, { url: served.url, workbook: responseWorkbook() })
            );
            resources.add('session', session.close);
          } else {
            // Bytes that are no workbook: the demo shows its error and never the grid.
            const session = await step('page-open-failed', () =>
              openSession(handle, { url: served.url, workbook: new Uint8Array(64), openMs: 5000 })
            );
            resources.add('session', session.close);
          }
        }
      });
      failures = scope.failures;
    } catch (error) {
      if (!(error instanceof RunStopped)) throw error;
      reason = error.reason;
      failures = error.failures;
    }
    const record = {
      stage,
      reason,
      browserGone: pid === 0 || !alive(pid),
      portFree: await deps.portFree(port),
      folderGone: folder !== null && !existsSync(folder),
      reportedFailures: failures.length,
    };
    out.push({ ...record, outcome: setupOutcome(record) });
  }
  return out;
}

const DEPS: BuildsDeps = {
  buildDemo,
  serveBuild,
  launch,
  portFree,
  freshPackageMarkers,
  runtimeOf,
  tmpRoot: () => tmpdir(),
};

/** Runs the `builds` command. Returns the report; the caller validates and prints it. */
export async function runBuilds(
  args: BuildsArgs,
  root: string,
  log: Log,
  deps: BuildsDeps = DEPS
): Promise<BuildsReport> {
  // The ports of both profiles and of the failed set-up checks.
  const ports = [args.port, args.port + 1, args.port + 3];
  let folder: string | null = null;
  const inner: ReleaseFailure[] = [];
  const { value, failures } = await withResources(async (resources) => {
    const own = mkdtempSync(join(deps.tmpRoot(), 'xlsx-response-'));
    folder = own;
    resources.add('build-folder', () => rmSync(own, { recursive: true, force: true }));
    const packages = packageMarkers(root);
    log('build the core package from the current sources');
    const freshPackage = await deps.freshPackageMarkers(own);
    const builds: BuildRecord[] = [];
    const runtime: RuntimeRecord[] = [];
    const retainControl: BuildsReport['retainControl'][number][] = [];
    let setup: BuildsReport['failedSetup'][number][] = [];
    let browser = '0';
    const large = largeWorkbook(args.largeRows, LARGE_COLS);
    for (const adapter of args.adapters) {
      for (const [k, profile] of PROFILES.entries()) {
        const out = join(own, `${adapter}-${profile}`);
        log(`build ${adapter} ${profile}`);
        await step('build-failed', () => deps.buildDemo(adapter, profile, out));
        const i = inventoryOf(out);
        builds.push({
          adapter,
          profile,
          scripts: i.scripts.length,
          lazyScripts: i.scripts.filter((s) => s.lazy).length,
          initialBytes: i.initialBytes,
          lazyBytes: i.lazyBytes,
          initialGzipBytes: i.initialGzipBytes,
          lazyGzipBytes: i.lazyGzipBytes,
          counterNames: i.counterNames.length,
          searched: i.searched,
          complete: i.complete,
        });
        const served = await step('serve-failed', () =>
          deps.serveBuild(adapter, out, args.port + k)
        );
        const close = once(served.close);
        resources.add(`server-${adapter}-${profile}`, close);
        const options = {
          adapter,
          profile,
          url: served.url,
          largeRows: args.largeRows,
          cycles: args.cycles,
          large,
          log,
        };
        const r = await deps.runtimeOf(deps.launch, options);
        inner.push(...r.failures);
        browser = r.browser;
        runtime.push(r.record);
        if (profile === 'production') {
          // The same check with a buffer twice the allowance kept by the page must fail.
          const retainedBytes = RETAINED_ALLOWANCE_BYTES * 2;
          const control = await deps.runtimeOf(deps.launch, {
            ...options,
            cycles: 1,
            retainBytes: retainedBytes,
          });
          inner.push(...control.failures);
          const reading = {
            adapter,
            retainedBytes,
            heapAfterOpenBytes: control.record.heapAfterOpenBytes,
            releasedHeapBytes: control.record.cycles[0]?.releasedHeapBytes ?? null,
          };
          retainControl.push({ ...reading, outcome: retainOutcome(reading) });
        }
        // Free the port before the next build serves; the scope releases it again with no effect.
        await close();
      }
      if (adapter === args.adapters[0])
        setup = await failedSetup(
          deps,
          args.port + 3,
          join(own, `${adapter}-production`),
          adapter,
          log
        );
    }
    const markers = args.adapters.map((a) => markersOf(a, builds));
    return { packages, freshPackage, builds, runtime, retainControl, setup, browser, markers };
  });
  let portsFree = true;
  for (const port of ports) portsFree &&= await deps.portFree(port);
  const foldersLeft = folder !== null && existsSync(folder) ? 1 : 0;
  const allFailures = [...inner, ...failures];
  for (const f of allFailures) log(`cleanup: ${f.owner} ${f.reason}`);
  const partial: Omit<BuildsReport, 'outcome'> = {
    schema: BUILDS_SCHEMA,
    version: BUILDS_VERSION,
    revision: revisionOf(root),
    browser: value.browser,
    selection: { adapters: args.adapters, largeRows: args.largeRows, cycles: args.cycles },
    freshPackage: value.freshPackage,
    packages: value.packages,
    builds: value.builds,
    markers: value.markers,
    runtime: value.runtime,
    retainControl: value.retainControl,
    failedSetup: value.setup,
    cleanup: { failures: allFailures.length, portsFree, foldersLeft },
  };
  return { ...partial, outcome: buildsOutcome(partial) };
}

/**
 * Checks the builds report before it leaves the process. The in-memory report is checked as it
 * is, so a number that is not finite is refused before serialization could turn it into null.
 */
export function checkedBuildsReport(report: BuildsReport): {
  report: BuildsReport;
  problem: string | null;
} {
  return { report, problem: validateBuildsReport(structuredClone(report)) };
}
