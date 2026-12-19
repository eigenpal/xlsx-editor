// The versioned report of the `builds` command (change `workbook-action-performance`, task 5.7)
// and its validator. Same rules as the response report (`report.ts`): own fields of a fixed set,
// fixed registries, finite numbers, exact coverage of the declared selection, and every outcome
// equal to a recomputation from the measured values. A missing reading is null and a gap, never
// zero. A refusal names a path of fixed names and indexes only.
//
// No ECMA-376 subclause applies: this file defines a report format.

import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';
import { LARGE_LIMITS } from './fixture.ts';
import { ADAPTERS, PROFILES, type AdapterName, type BuildProfile } from './names.ts';
import { STOP_REASONS, type StopReason } from './resources.ts';

export const BUILDS_SCHEMA = 'xlsx-action-builds';
export const BUILDS_VERSION = 2;

/** The retained heap that one release may leave above the starting heap, fixed before any run. */
export const RETAINED_ALLOWANCE_BYTES = 16 * 1024 * 1024;

/** The most open and release cycles of one build. */
export const MAX_CYCLES = 10;

export const SETUP_STAGES = [
  'port-taken',
  'build-failure',
  'page-open-failure',
  'release-throws',
] as const;
export type SetupStage = (typeof SETUP_STAGES)[number];

/** The reason with which each failed set-up stage must stop, or null for a stage that succeeds. */
export const SETUP_EXPECTED: Readonly<Record<SetupStage, StopReason | null>> = {
  'port-taken': 'serve-failed',
  'build-failure': 'build-failed',
  'page-open-failure': 'page-open-failed',
  'release-throws': null,
};

export interface BuildRecord {
  readonly adapter: AdapterName;
  readonly profile: BuildProfile;
  readonly scripts: number;
  readonly lazyScripts: number;
  readonly initialBytes: number;
  readonly lazyBytes: number;
  readonly initialGzipBytes: number;
  readonly lazyGzipBytes: number;
  readonly counterNames: number;
  readonly searched: number;
  readonly complete: boolean;
}

export interface CycleRecord {
  readonly largeHeapBytes: number | null;
  readonly releasedHeapBytes: number | null;
  readonly nodes: number | null;
  readonly listeners: number | null;
}

export interface RuntimeRecord {
  readonly adapter: AdapterName;
  readonly profile: BuildProfile;
  readonly openMs: number;
  /** Script and task time of all open and release cycles: advisory. Null when unread. */
  readonly cycleScriptMs: number | null;
  readonly cycleTaskMs: number | null;
  readonly heapAfterOpenBytes: number | null;
  readonly peakMiB: number;
  readonly pageErrors: number;
  /** Each large open showed its last cell, and each release showed the small workbook again. */
  readonly shapeVerified: boolean;
  readonly cycles: readonly CycleRecord[];
  readonly allowanceBytes: number;
  readonly sensitive: boolean;
  readonly outcome: 'pass' | 'fail' | 'gap';
}

export interface BuildsReport {
  readonly schema: typeof BUILDS_SCHEMA;
  readonly version: typeof BUILDS_VERSION;
  readonly revision: string;
  readonly browser: string;
  readonly selection: {
    readonly adapters: readonly AdapterName[];
    readonly largeRows: number;
    readonly cycles: number;
  };
  /** The core package built from the current sources into a temporary folder: required. */
  readonly freshPackage: {
    readonly files: number;
    readonly counterNames: readonly string[];
    /** The same build with the counters kept holds every name: the search works. */
    readonly sensitive: boolean;
    readonly complete: boolean;
    readonly outcome: 'clean' | 'leak' | 'unavailable';
  };
  /** The existing `packages/core/dist`, read only: information, as it may predate the sources. */
  readonly packages: {
    readonly files: number;
    readonly counterNames: readonly string[];
    readonly stale: boolean;
    readonly complete: boolean;
    readonly outcome: 'clean' | 'leak' | 'stale' | 'unavailable';
  };
  readonly builds: readonly BuildRecord[];
  readonly markers: readonly {
    readonly adapter: AdapterName;
    readonly productionClean: boolean;
    readonly sensitive: boolean;
    readonly outcome: 'pass' | 'fail' | 'gap';
  }[];
  readonly runtime: readonly RuntimeRecord[];
  /** The cleanup check with a buffer kept by the page: it must fail. */
  readonly retainControl: readonly {
    readonly adapter: AdapterName;
    readonly retainedBytes: number;
    readonly heapAfterOpenBytes: number | null;
    readonly releasedHeapBytes: number | null;
    readonly outcome: 'detected' | 'missed';
  }[];
  readonly failedSetup: readonly {
    readonly stage: SetupStage;
    /** The bounded reason with which the stage stopped, or null when it did not stop. */
    readonly reason: StopReason | null;
    readonly browserGone: boolean;
    readonly portFree: boolean;
    readonly folderGone: boolean;
    readonly reportedFailures: number;
    readonly outcome: 'pass' | 'fail';
  }[];
  readonly cleanup: {
    readonly failures: number;
    readonly portsFree: boolean;
    readonly foldersLeft: number;
  };
  readonly outcome: 'pass' | 'fail';
}

// ------------------------------------------------------------------ outcomes

export function freshPackageOutcome(
  p: Omit<BuildsReport['freshPackage'], 'outcome'>
): BuildsReport['freshPackage']['outcome'] {
  if (!p.complete || p.files === 0 || !p.sensitive) return 'unavailable';
  return p.counterNames.length > 0 ? 'leak' : 'clean';
}

export function packagesOutcome(
  p: Omit<BuildsReport['packages'], 'outcome'>
): BuildsReport['packages']['outcome'] {
  if (!p.complete || p.files === 0) return 'unavailable';
  if (p.counterNames.length > 0) return 'leak';
  return p.stale ? 'stale' : 'clean';
}

/** The marker verdict of one adapter from its two build records. */
export function markersOf(
  adapter: AdapterName,
  builds: readonly BuildRecord[]
): BuildsReport['markers'][number] {
  const production = builds.find((b) => b.adapter === adapter && b.profile === 'production');
  const instrumented = builds.find((b) => b.adapter === adapter && b.profile === 'instrumented');
  const productionClean = production !== undefined && production.counterNames === 0;
  const sensitive =
    instrumented !== undefined &&
    instrumented.scripts > 0 &&
    instrumented.searched > 0 &&
    instrumented.counterNames === instrumented.searched;
  const complete = production?.complete === true && instrumented?.complete === true;
  return {
    adapter,
    productionClean,
    sensitive,
    outcome: !complete || !sensitive ? 'gap' : productionClean ? 'pass' : 'fail',
  };
}

/** The verdict of one runtime record from its readings. */
export function runtimeVerdict(
  r: Omit<RuntimeRecord, 'sensitive' | 'outcome'>,
  cycles: number
): Pick<RuntimeRecord, 'sensitive' | 'outcome'> {
  const base = r.heapAfterOpenBytes;
  // A page always holds nodes and a heap, and a browser always holds memory: zero is no reading.
  const read =
    base !== null &&
    base > 0 &&
    r.peakMiB > 0 &&
    r.cycleScriptMs !== null &&
    r.cycleTaskMs !== null &&
    r.cycles.length === cycles &&
    r.cycles.every(
      (c) =>
        c.largeHeapBytes !== null &&
        c.releasedHeapBytes !== null &&
        c.nodes !== null &&
        c.nodes > 0 &&
        c.listeners !== null
    );
  if (!read) return { sensitive: false, outcome: 'gap' };
  const sensitive = r.cycles.every((c) => c.largeHeapBytes! - base > r.allowanceBytes);
  const released = r.cycles.every((c) => c.releasedHeapBytes! - base <= r.allowanceBytes);
  if (r.pageErrors > 0) return { sensitive, outcome: 'fail' };
  if (!r.shapeVerified || !sensitive) return { sensitive, outcome: 'gap' };
  return { sensitive, outcome: released ? 'pass' : 'fail' };
}

export function retainOutcome(
  c: Omit<BuildsReport['retainControl'][number], 'outcome'>
): 'detected' | 'missed' {
  return c.heapAfterOpenBytes !== null &&
    c.releasedHeapBytes !== null &&
    c.releasedHeapBytes - c.heapAfterOpenBytes > RETAINED_ALLOWANCE_BYTES
    ? 'detected'
    : 'missed';
}

export function setupOutcome(
  s: Omit<BuildsReport['failedSetup'][number], 'outcome'>
): 'pass' | 'fail' {
  const injected = s.stage === 'release-throws' ? 1 : 0;
  return s.reason === SETUP_EXPECTED[s.stage] &&
    s.browserGone &&
    s.portFree &&
    s.folderGone &&
    s.reportedFailures === injected
    ? 'pass'
    : 'fail';
}

export function buildsOutcome(r: Omit<BuildsReport, 'outcome'>): 'pass' | 'fail' {
  const failed =
    r.freshPackage.outcome !== 'clean' ||
    r.packages.outcome === 'leak' ||
    r.markers.some((m) => m.outcome !== 'pass') ||
    r.runtime.some((x) => x.outcome !== 'pass') ||
    r.retainControl.some((c) => c.outcome !== 'detected') ||
    r.failedSetup.length !== SETUP_STAGES.length ||
    r.failedSetup.some((s) => s.outcome !== 'pass') ||
    r.cleanup.failures > 0 ||
    !r.cleanup.portsFree ||
    r.cleanup.foldersLeft > 0;
  return failed ? 'fail' : 'pass';
}

// ------------------------------------------------------------------ validator

type Check = (value: unknown, path: string) => void;
class ReportError extends Error {}
const fail = (path: string, why: string): never => {
  throw new ReportError(`${path}: ${why}`);
};
const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' &&
  v !== null &&
  !Array.isArray(v) &&
  Object.getPrototypeOf(v) === Object.prototype;
const num: Check = (v, p) => {
  if (typeof v !== 'number' || !Number.isFinite(v) || v < 0 || v > 1e12)
    fail(p, 'a finite number from 0');
};
const int: Check = (v, p) => {
  num(v, p);
  if (!Number.isInteger(v)) fail(p, 'a whole number');
};
const orNull =
  (c: Check): Check =>
  (v, p) =>
    v === null ? undefined : c(v, p);
const bool: Check = (v, p) => {
  if (typeof v !== 'boolean') fail(p, 'a boolean');
};
const oneOf =
  (values: readonly unknown[]): Check =>
  (v, p) => {
    if (!values.includes(v)) fail(p, 'a value outside the registry');
  };
const pattern =
  (re: RegExp): Check =>
  (v, p) => {
    if (typeof v !== 'string' || v.length > 64 || !re.test(v))
      fail(p, 'an identifier outside the allowlist');
  };
const list =
  (c: Check, max: number, min = 0): Check =>
  (v, p) => {
    if (!Array.isArray(v) || v.length > max || v.length < min)
      fail(p, `a list of ${min} to ${max} items`);
    (v as unknown[]).forEach((item, i) => c(item, `${p}[${i}]`));
  };
const shape =
  (fields: Record<string, Check>): Check =>
  (v, p) => {
    if (!isRecord(v)) return fail(p, 'an object');
    for (const key of Object.keys(v))
      if (!Object.hasOwn(fields, key)) fail(p, 'an object with a field outside the contract');
    for (const [key, check] of Object.entries(fields)) {
      if (!Object.hasOwn(v, key)) fail(`${p}.${key}`, 'a missing field');
      check(v[key], `${p}.${key}`);
    }
  };

const NAMES = workCounterNames() as readonly string[];
const counterList = list(oneOf(NAMES), NAMES.length);

const reportCheck = shape({
  schema: oneOf([BUILDS_SCHEMA]),
  version: oneOf([BUILDS_VERSION]),
  revision: pattern(/^(?:[0-9a-f]{7,40}|worktree|unknown)$/),
  browser: pattern(/^[0-9][0-9.]{0,31}$/),
  selection: shape({
    adapters: list(oneOf(ADAPTERS), ADAPTERS.length, 1),
    largeRows: int,
    cycles: int,
  }),
  freshPackage: shape({
    files: int,
    counterNames: counterList,
    sensitive: bool,
    complete: bool,
    outcome: oneOf(['clean', 'leak', 'unavailable']),
  }),
  packages: shape({
    files: int,
    counterNames: counterList,
    stale: bool,
    complete: bool,
    outcome: oneOf(['clean', 'leak', 'stale', 'unavailable']),
  }),
  builds: list(
    shape({
      adapter: oneOf(ADAPTERS),
      profile: oneOf(PROFILES),
      scripts: int,
      lazyScripts: int,
      initialBytes: int,
      lazyBytes: int,
      initialGzipBytes: int,
      lazyGzipBytes: int,
      counterNames: int,
      searched: int,
      complete: bool,
    }),
    ADAPTERS.length * PROFILES.length,
    1
  ),
  markers: list(
    shape({
      adapter: oneOf(ADAPTERS),
      productionClean: bool,
      sensitive: bool,
      outcome: oneOf(['pass', 'fail', 'gap']),
    }),
    ADAPTERS.length,
    1
  ),
  runtime: list(
    shape({
      adapter: oneOf(ADAPTERS),
      profile: oneOf(PROFILES),
      openMs: num,
      cycleScriptMs: orNull(num),
      cycleTaskMs: orNull(num),
      heapAfterOpenBytes: orNull(int),
      peakMiB: num,
      pageErrors: int,
      shapeVerified: bool,
      cycles: list(
        shape({
          largeHeapBytes: orNull(int),
          releasedHeapBytes: orNull(int),
          nodes: orNull(int),
          listeners: orNull(int),
        }),
        MAX_CYCLES
      ),
      allowanceBytes: oneOf([RETAINED_ALLOWANCE_BYTES]),
      sensitive: bool,
      outcome: oneOf(['pass', 'fail', 'gap']),
    }),
    ADAPTERS.length * PROFILES.length,
    1
  ),
  retainControl: list(
    shape({
      adapter: oneOf(ADAPTERS),
      retainedBytes: int,
      heapAfterOpenBytes: orNull(int),
      releasedHeapBytes: orNull(int),
      outcome: oneOf(['detected', 'missed']),
    }),
    ADAPTERS.length,
    1
  ),
  failedSetup: list(
    shape({
      stage: oneOf(SETUP_STAGES),
      reason: orNull(oneOf(STOP_REASONS)),
      browserGone: bool,
      portFree: bool,
      folderGone: bool,
      reportedFailures: int,
      outcome: oneOf(['pass', 'fail']),
    }),
    SETUP_STAGES.length,
    SETUP_STAGES.length
  ),
  cleanup: shape({ failures: int, portsFree: bool, foldersLeft: int }),
  outcome: oneOf(['pass', 'fail']),
});

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

function consistency(r: BuildsReport): void {
  const s = r.selection;
  if (new Set(s.adapters).size !== s.adapters.length)
    fail('report.selection.adapters', 'a repeated adapter');
  if (s.largeRows < 1 || s.largeRows > LARGE_LIMITS.rows)
    fail('report.selection.largeRows', 'out of range');
  if (s.cycles < 1 || s.cycles > MAX_CYCLES) fail('report.selection.cycles', 'out of range');
  const pairs = s.adapters.flatMap((a) => PROFILES.map((p) => `${a}|${p}`));
  const keyOf = (x: { adapter: string; profile: string }) => `${x.adapter}|${x.profile}`;
  if (!same(r.builds.map(keyOf), pairs))
    fail('report.builds', 'records that differ from the selection');
  if (!same(r.runtime.map(keyOf), pairs))
    fail('report.runtime', 'records that differ from the selection');
  if (
    !same(
      r.markers.map((m) => m.adapter),
      s.adapters
    )
  )
    fail('report.markers', 'records that differ from the selection');
  if (
    !same(
      r.retainControl.map((m) => m.adapter),
      s.adapters
    )
  )
    fail('report.retainControl', 'records that differ from the selection');
  if (
    !same(
      r.failedSetup.map((f) => f.stage),
      SETUP_STAGES
    )
  )
    fail('report.failedSetup', 'stages out of order');
  r.builds.forEach((b, i) => {
    if (b.searched !== NAMES.length || b.counterNames > b.searched)
      fail(`report.builds[${i}]`, 'counts outside the counter list');
    if (b.lazyScripts > b.scripts) fail(`report.builds[${i}]`, 'more lazy scripts than scripts');
    // A build that the page can run has an entry script with bytes, and a lazy byte count only
    // with lazy scripts.
    if (b.scripts - b.lazyScripts < 1 || b.initialBytes < 1 || b.initialGzipBytes < 1)
      fail(`report.builds[${i}]`, 'a build with no initial script');
    if (b.lazyScripts > 0 !== b.lazyBytes > 0 || b.lazyScripts > 0 !== b.lazyGzipBytes > 0)
      fail(`report.builds[${i}]`, 'lazy bytes that disagree with the lazy scripts');
  });
  r.retainControl.forEach((c, i) => {
    if (c.retainedBytes !== RETAINED_ALLOWANCE_BYTES * 2)
      fail(`report.retainControl[${i}].retainedBytes`, 'a control other than twice the allowance');
  });
  const { outcome: fo, ...fresh } = r.freshPackage;
  if (fo !== freshPackageOutcome(fresh))
    fail('report.freshPackage.outcome', 'an outcome that its values do not give');
  const { outcome: po, ...pkg } = r.packages;
  if (po !== packagesOutcome(pkg))
    fail('report.packages.outcome', 'an outcome that its values do not give');
  r.markers.forEach((m, i) => {
    if (!same(m, markersOf(m.adapter, r.builds)))
      fail(`report.markers[${i}]`, 'a verdict that the builds do not give');
  });
  r.runtime.forEach((x, i) => {
    const { sensitive, outcome, ...rest } = x;
    if (!same({ sensitive, outcome }, runtimeVerdict(rest, s.cycles)))
      fail(`report.runtime[${i}]`, 'a verdict that its readings do not give');
  });
  r.retainControl.forEach((c, i) => {
    const { outcome, ...rest } = c;
    if (outcome !== retainOutcome(rest))
      fail(`report.retainControl[${i}]`, 'a verdict that its readings do not give');
  });
  r.failedSetup.forEach((f, i) => {
    const { outcome, ...rest } = f;
    if (outcome !== setupOutcome(rest))
      fail(`report.failedSetup[${i}]`, 'a verdict that its values do not give');
  });
  if (r.outcome !== buildsOutcome(r))
    fail('report.outcome', 'an outcome that the report does not give');
}

/** Checks `value` as a builds report. Returns the reason of the first refusal, or null. */
export function validateBuildsReport(value: unknown): string | null {
  try {
    reportCheck(value, 'report');
    consistency(value as BuildsReport);
    return null;
  } catch (error) {
    if (error instanceof ReportError) return error.message;
    throw error;
  }
}
