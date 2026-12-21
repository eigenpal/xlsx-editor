// Tests of the builds report contract: a report built from the real outcome functions passes,
// and each corruption is refused, among them a private path, another version, missing builds, a
// counter leak marked as a pass and a missing reading turned into zero. No build and no browser.

import { describe, expect, test } from 'bun:test';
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
  SETUP_EXPECTED,
  SETUP_STAGES,
  validateBuildsReport,
  type BuildRecord,
  type BuildsReport,
} from './builds-report.ts';
import { checkedBuildsReport } from './compare-builds.ts';
import { PROFILES, type AdapterName } from './names.ts';

const NAMES = workCounterNames().length;
const MIB = 1024 * 1024;

function reportOf(adapters: readonly AdapterName[] = ['react', 'vue'], cycles = 2): BuildsReport {
  const builds: BuildRecord[] = adapters.flatMap((adapter) =>
    PROFILES.map((profile) => ({
      adapter,
      profile,
      scripts: 12,
      lazyScripts: 9,
      initialBytes: 400_000,
      lazyBytes: 2_000_000,
      initialGzipBytes: 120_000,
      lazyGzipBytes: 600_000,
      counterNames: profile === 'production' ? 0 : NAMES,
      searched: NAMES,
      complete: true,
    }))
  );
  const runtime = builds.map(({ adapter, profile }) => {
    const reading = {
      adapter,
      profile,
      openMs: 900,
      cycleScriptMs: 1200,
      cycleTaskMs: 2400,
      heapAfterOpenBytes: 20 * MIB,
      peakMiB: 400,
      pageErrors: 0,
      shapeVerified: true,
      cycles: Array.from({ length: cycles }, () => ({
        largeHeapBytes: 80 * MIB,
        releasedHeapBytes: 22 * MIB,
        nodes: 900,
        listeners: 40,
      })),
      allowanceBytes: RETAINED_ALLOWANCE_BYTES,
    };
    return { ...reading, ...runtimeVerdict(reading, cycles) };
  });
  const retainControl = adapters.map((adapter) => {
    const reading = {
      adapter,
      retainedBytes: RETAINED_ALLOWANCE_BYTES * 2,
      heapAfterOpenBytes: 20 * MIB,
      releasedHeapBytes: 54 * MIB,
    };
    return { ...reading, outcome: retainOutcome(reading) };
  });
  const failedSetup = SETUP_STAGES.map((stage) => {
    const record = {
      stage,
      reason: SETUP_EXPECTED[stage],
      browserGone: true,
      portFree: true,
      folderGone: true,
      reportedFailures: stage === 'release-throws' ? 1 : 0,
    };
    return { ...record, outcome: setupOutcome(record) };
  });
  const fresh = { files: 30, counterNames: [], sensitive: true, complete: true };
  const pkg = { files: 30, counterNames: [], stale: false, complete: true };
  const partial: Omit<BuildsReport, 'outcome'> = {
    schema: BUILDS_SCHEMA,
    version: BUILDS_VERSION,
    revision: 'worktree',
    browser: '140.0.7339.16',
    selection: { adapters, largeRows: 20_000, cycles },
    freshPackage: { ...fresh, outcome: freshPackageOutcome(fresh) },
    packages: { ...pkg, outcome: packagesOutcome(pkg) },
    builds,
    markers: adapters.map((a) => markersOf(a, builds)),
    runtime,
    retainControl,
    failedSetup,
    cleanup: { failures: 0, portsFree: true, foldersLeft: 0 },
  };
  return { ...partial, outcome: buildsOutcome(partial) };
}

type Mutable = Record<string, any>;
const copyOf = (r: BuildsReport = reportOf()): Mutable => structuredClone(r) as Mutable;

describe('builds report', () => {
  test('a report built from the outcome functions passes', () => {
    const r = reportOf();
    expect(r.outcome).toBe('pass');
    expect(validateBuildsReport(structuredClone(r))).toBeNull();
    expect(validateBuildsReport(JSON.parse(JSON.stringify(r)))).toBeNull();
    expect(validateBuildsReport(structuredClone(reportOf(['vue'], 1)))).toBeNull();
  });

  test('a private path field, an injected key or a foreign counter name is refused, with no echo', () => {
    const path = copyOf();
    path.builds[0].dir = '/home/someone/private';
    const ctor = copyOf();
    Object.defineProperty(ctor, 'constructor', {
      value: { x: 1 },
      enumerable: true,
      writable: true,
      configurable: true,
    });
    const name = copyOf();
    name.freshPackage.counterNames = ['/home/someone/private'];
    for (const bad of [path, ctor, name]) {
      const why = validateBuildsReport(bad);
      expect(why).not.toBeNull();
      expect(why).not.toContain('someone');
    }
  });

  test('another version, no builds, or builds that differ from the selection are refused', () => {
    const edits: ((r: Mutable) => void)[] = [
      (r) => (r.version = 9999),
      (r) => (r.version = 1),
      (r) => (r.builds = []),
      (r) => r.builds.pop(),
      (r) => r.runtime.pop(),
      (r) => r.markers.pop(),
      (r) => r.retainControl.pop(),
      (r) => r.failedSetup.pop(),
      (r) => (r.failedSetup = [...r.failedSetup].reverse()),
      (r) => (r.selection.adapters = ['react']),
      (r) => (r.selection.cycles = 3),
      (r) => (r.builds[1].searched = 0),
    ];
    for (const edit of edits) {
      const r = copyOf();
      edit(r);
      expect(validateBuildsReport(r)).not.toBeNull();
    }
  });

  test('a counter leak, a missed control or a cleanup failure with a pass is refused', () => {
    const edits: ((r: Mutable) => void)[] = [
      // A production build that holds a counter name.
      (r) => (r.builds[0].counterNames = 1),
      (r) => (r.freshPackage.counterNames = [workCounterNames()[0]]),
      (r) => (r.packages.counterNames = [workCounterNames()[0]]),
      (r) => (r.retainControl[0].releasedHeapBytes = 21 * MIB),
      (r) => (r.failedSetup[0].portFree = false),
      (r) => (r.failedSetup[1].reason = 'unexpected-error'),
      (r) => (r.cleanup.failures = 1),
      (r) => (r.cleanup.foldersLeft = 1),
    ];
    for (const edit of edits) {
      const r = copyOf();
      edit(r);
      expect(validateBuildsReport(r)).not.toBeNull();
    }
    const leak = copyOf();
    leak.freshPackage.counterNames = [workCounterNames()[0]];
    leak.freshPackage.outcome = 'leak';
    leak.outcome = 'fail';
    expect(validateBuildsReport(leak)).toBeNull();
  });

  test('a missing reading is null and a gap, never zero and never a pass', () => {
    const reading = { ...reportOf().runtime[0]! };
    const { sensitive: _s, outcome: _o, ...rest } = reading;
    expect(runtimeVerdict({ ...rest, heapAfterOpenBytes: null }, 2).outcome).toBe('gap');
    expect(runtimeVerdict({ ...rest, cycleScriptMs: null }, 2).outcome).toBe('gap');
    expect(
      runtimeVerdict({ ...rest, cycles: [rest.cycles[0]!, { ...rest.cycles[1]!, nodes: null }] }, 2)
        .outcome
    ).toBe('gap');
    expect(runtimeVerdict({ ...rest, cycles: [rest.cycles[0]!] }, 2).outcome).toBe('gap');
    expect(runtimeVerdict({ ...rest, shapeVerified: false }, 2).outcome).toBe('gap');
    expect(runtimeVerdict({ ...rest, pageErrors: 1 }, 2).outcome).toBe('fail');
    const passWithNull = copyOf();
    passWithNull.runtime[0].heapAfterOpenBytes = null;
    expect(validateBuildsReport(passWithNull)).toContain('report.runtime[0]');
  });

  test('an empty build, a zero peak, zero nodes or another control size is refused', () => {
    const edits: ((r: Mutable) => void)[] = [
      (r) => (r.runtime[0].peakMiB = 0),
      (r) => (r.runtime[0].cycles[0].nodes = 0),
      (r) => (r.runtime[0].heapAfterOpenBytes = 0),
      (r) =>
        Object.assign(r.builds[0], {
          scripts: 0,
          lazyScripts: 0,
          initialBytes: 0,
          initialGzipBytes: 0,
          lazyBytes: 0,
          lazyGzipBytes: 0,
        }),
      (r) => Object.assign(r.builds[1], { scripts: 0, lazyScripts: 0 }),
      (r) => Object.assign(r.builds[0], { lazyScripts: 0 }),
      (r) => Object.assign(r.builds[0], { scripts: 9, lazyScripts: 9 }),
      (r) => (r.retainControl[0].retainedBytes = 0),
      (r) => (r.retainControl[0].retainedBytes = RETAINED_ALLOWANCE_BYTES * 3),
    ];
    for (const edit of edits) {
      const r = copyOf();
      edit(r);
      expect(validateBuildsReport(r)).not.toBeNull();
    }
  });

  test('a release over the allowance fails, and a large open under it cannot prove a leak check', () => {
    const { sensitive: _s, outcome: _o, ...rest } = reportOf().runtime[0]!;
    const over = rest.cycles.map((c) => ({
      ...c,
      releasedHeapBytes: 20 * MIB + RETAINED_ALLOWANCE_BYTES + 1,
    }));
    expect(runtimeVerdict({ ...rest, cycles: over }, 2).outcome).toBe('fail');
    const small = rest.cycles.map((c) => ({
      ...c,
      largeHeapBytes: 20 * MIB + RETAINED_ALLOWANCE_BYTES,
    }));
    expect(runtimeVerdict({ ...rest, cycles: small }, 2)).toEqual({
      sensitive: false,
      outcome: 'gap',
    });
  });

  test('incomplete scans and stale packages are gaps, never clean', () => {
    expect(
      freshPackageOutcome({ files: 30, counterNames: [], sensitive: true, complete: false })
    ).toBe('unavailable');
    expect(
      freshPackageOutcome({ files: 30, counterNames: [], sensitive: false, complete: true })
    ).toBe('unavailable');
    expect(packagesOutcome({ files: 30, counterNames: [], stale: true, complete: true })).toBe(
      'stale'
    );
    expect(packagesOutcome({ files: 30, counterNames: [], stale: false, complete: false })).toBe(
      'unavailable'
    );
    const builds = reportOf().builds.map((b) => ({ ...b, complete: b.profile !== 'instrumented' }));
    expect(markersOf('react', builds).outcome).toBe('gap');
  });

  test('a number that is not finite is refused before serialization', () => {
    const r = copyOf();
    r.runtime[0].openMs = Number.NaN;
    expect(checkedBuildsReport(r as BuildsReport).problem).toContain('finite number');
  });
});
