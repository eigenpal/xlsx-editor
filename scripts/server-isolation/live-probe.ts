#!/usr/bin/env bun
// Guarded, benign live probe of the Linux executor (server-workbook-calculation, task 1.3).
// Test-only harness. It runs on a host with delegated cgroup v2 controllers and a rootless
// container runtime, and it refuses to start on a busy host.
//
//   bun scripts/server-isolation/live-probe.ts --seccomp <file> --seccomp-sha256 <hex>
//
// External prerequisites, all explicit: Node.js 24 as `node` on PATH, the container client as
// `docker` on PATH with a rootless runtime socket in the user runtime directory, `systemd-run`,
// `systemctl` and `busctl` in /usr/bin, and an operator-supplied system call profile pinned by
// SHA-256. The project ships no profile.
//
// The guarded host executor of `host-run.ts` runs the probe; the study launcher `study.ts` shares
// it. One run uses a fresh namespace `xiso<6 letters or digits>`. It creates only: a work directory
// under the ignored `local/triage/server-isolation/`, one image tagged for the namespace, the
// transient units `<ns>.slice`, `<ns>-work.slice`, `<ns>-sup.scope` and the worker slices and
// containers that the executor makes. At the end it kills the namespace group, removes only
// containers with the namespace label and name, stops only `<ns>.slice`, removes only its image
// and its work files, and verifies each. It never touches another unit, container or image.
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  DEFAULT_PAYLOAD,
  PROBE_ENTRIES,
  type TrustedPayload,
  buildBundles,
  isTrustedPayload,
} from './build-bundles';
import { readRunFile } from './bounded-read';
import { type HostRunPlan, hostGuards, nodeHostPort, runHost } from './host-run';
import { stageImage } from './stage-image';
import { readBridgeSummary } from '../server-diagnostics/bridge';
import { DIAGNOSTIC_LIMITS } from '../server-diagnostics/catalog';

const GiB = 1024 ** 3;
const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

/** A fresh probe namespace: `xiso` and six lowercase letters or digits. */
export const PROBE_NAMESPACE = /^xiso[a-z0-9]{6}$/;

/**
 * The exact cases of each probe supervisor, in order. A result file passes only with exactly
 * these cases, each passed: a missing, extra, repeated or reordered case fails the run.
 */
export const PROBE_CASES: Readonly<Record<TrustedPayload, readonly string[]>> = Object.freeze({
  test: Object.freeze([
    'refuse: wrong image',
    'refuse: wrong profile hash',
    'refuse: wrong bundle hash',
    'refuse: envelope expected lower than the kernel value',
    'open',
    'idle',
    'count',
    'deny inside the worker',
    'echo through the payload link',
    'cancel acknowledged',
    'cancel not acknowledged',
    'two workers, third refused',
    'user close',
    'resident operations',
    'close',
    'CPU budget',
    'resident CPU budget across attempts',
    'close lowered executor',
    'resident idle expiry',
    'close idle executor',
    'client error output (local diagnosis only)',
  ]),
  echo: Object.freeze([
    'executor open',
    'compose',
    'activation',
    'tiny echo',
    'ordered edits',
    'unsupported compute',
    'two-worker admission',
    'confirmed session exit',
    'ordered cleanup',
  ]),
  synthetic: Object.freeze([
    'executor open',
    'compose',
    'activation',
    'tiny echo',
    'ordered edits',
    'counted work',
    'cancellation',
    'two-worker admission',
    'confirmed session exit',
    'ordered cleanup',
  ]),
});

/** Largest result file that the probe reads. */
export const MAX_RESULTS_BYTES = 256 * 1024;
const MAX_RESULT_ROWS = 64;
const MAX_CASE_NAME = 96;

const USAGE =
  'usage: bun scripts/server-isolation/live-probe.ts --seccomp <file> --seccomp-sha256 <hex> [--payload test|echo|synthetic]';

export interface LiveArgs {
  readonly seccomp: string;
  readonly seccompSha256: string;
  readonly payload: TrustedPayload;
}

/** Parse the command line strictly. Unknown, repeated or missing values are refused. */
export function parseLiveArgs(
  argv: readonly string[]
): { ok: true; value: LiveArgs } | { ok: false; reason: string } {
  const seen = new Map<string, string>();
  for (let i = 0; i < argv.length; i += 2) {
    const name = argv[i];
    const value = argv[i + 1];
    if (!['--seccomp', '--seccomp-sha256', '--payload'].includes(name) || seen.has(name))
      return { ok: false, reason: USAGE };
    if (value === undefined || value.startsWith('--')) return { ok: false, reason: USAGE };
    seen.set(name, value);
  }
  const seccomp = seen.get('--seccomp');
  const seccompSha256 = seen.get('--seccomp-sha256');
  const payload = seen.get('--payload') ?? DEFAULT_PAYLOAD;
  if (!seccomp || !seccompSha256 || !/^[0-9a-f]{64}$/.test(seccompSha256))
    return { ok: false, reason: USAGE };
  if (!isTrustedPayload(payload)) return { ok: false, reason: 'payload-unknown' };
  return { ok: true, value: { seccomp, seccompSha256, payload } };
}

/** The probe supervisor command line of each payload. Only paths of this run appear in it. */
export function supervisorCommand(
  payload: TrustedPayload,
  files: {
    readonly node: string;
    readonly probe: string;
    readonly config: string;
    readonly store: string;
    readonly results: string;
  }
): string[] {
  if (payload === 'test') return [files.node, files.probe, files.config, files.results];
  return [files.node, files.probe, files.config, files.store, files.results, '--payload', payload];
}

export type ResultRow = {
  readonly case: string;
  readonly pass: boolean;
  readonly diagnostics?: unknown;
  readonly meter?: unknown;
};
export type ResultsRead =
  | { readonly ok: true; readonly rows: readonly ResultRow[] }
  | {
      readonly ok: false;
      readonly reason: 'missing' | 'outside-run' | 'not-regular' | 'too-large' | 'malformed';
    };

interface MeterCounts {
  readonly accepted: number;
  readonly dropped: number;
  readonly callbackErrors: number;
}

/** A probe can export only the three counters that the transport owns. */
function readMeter(value: unknown): MeterCounts | null {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return null;
  const keys = ['accepted', 'dropped', 'callbackErrors'] as const;
  if (Object.keys(value).length !== keys.length) return null;
  const counts = value as MeterCounts;
  for (const key of keys) {
    if (!Object.hasOwn(counts, key) || !Number.isSafeInteger(counts[key]) || counts[key] < 0)
      return null;
  }
  return {
    accepted: counts.accepted,
    dropped: counts.dropped,
    callbackErrors: counts.callbackErrors,
  };
}

const labels = new Set(Object.values(PROBE_CASES).flat());
const counters = [
  'launchMs',
  'runMs',
  'cancelAckMs',
  'cpuMicros',
  'memoryPeakBytes',
  'oomKills',
  'pidsPeak',
  'stdoutBytes',
  'stderrBytes',
  'bytes',
  'slotsPeak',
  'peakResidents',
  'jobsEnded',
  'workersRetired',
  'reservedBytes',
  'retainedStorageBytes',
  'heldSlots',
  'releases',
  'kills',
  'exits',
  'cleanups',
  'killWriteFailures',
] as const;

/** Build a fresh report row. A failed check must not publish the rejected input either. */
function reportRow(input: Record<string, unknown>): ResultRow | null {
  const name = input.case;
  if (
    typeof name !== 'string' ||
    name.length > MAX_CASE_NAME ||
    !labels.has(name) ||
    typeof input.pass !== 'boolean'
  )
    return null;
  const metrics: Partial<Record<(typeof counters)[number], number>> = {};
  for (const key of counters) {
    const n = input[key];
    if (typeof n === 'number' && n >= 0 && n <= Number.MAX_SAFE_INTEGER) metrics[key] = n;
  }
  const row = { case: name, pass: input.pass, ...metrics };
  if (name !== 'ordered cleanup') {
    return Object.hasOwn(input, 'meter') || Object.hasOwn(input, 'diagnostics') ? null : row;
  }
  const meter = readMeter(input.meter);
  const diagnostics = readBridgeSummary(input.diagnostics, 2);
  return meter && diagnostics ? { ...row, meter, diagnostics } : null;
}

/**
 * Read the result file of this run: a regular file directly in the run directory, at most
 * `MAX_RESULTS_BYTES`, opened without following a link. Every row must be an object with a short
 * case name and a boolean `pass`. Only known labels and validated measurements leave the reader.
 */
export function readResults(path: string, runDir: string): ResultsRead {
  const read = readRunFile(path, runDir, MAX_RESULTS_BYTES);
  if (!read.ok) return read;
  const text = read.text;
  let parsed: unknown;
  try {
    parsed = JSON.parse(text);
  } catch {
    return { ok: false, reason: 'malformed' };
  }
  if (!Array.isArray(parsed) || parsed.length > MAX_RESULT_ROWS)
    return { ok: false, reason: 'malformed' };
  const rows: ResultRow[] = [];
  for (const row of parsed) {
    if (!row || typeof row !== 'object' || Array.isArray(row))
      return { ok: false, reason: 'malformed' };
    const safe = reportRow(row);
    if (!safe) return { ok: false, reason: 'malformed' };
    rows.push(safe);
  }
  return { ok: true, rows };
}

export interface ResultsCheck {
  readonly ok: boolean;
  readonly reason: 'cases-mismatch' | 'case-failed' | 'diagnostics-incomplete' | null;
  readonly passed: number;
  readonly total: number;
  readonly expected: number;
}

/**
 * The functional cases and their measurements have independent verdicts. Both resident
 * probes submit four echoes, one computation and one checkpoint. The synthetic probe also
 * completes 100,000 units in ten chunks. A missing measurement never counts as zero.
 */
function completeDiagnostics(row: ResultRow, counted: boolean): boolean {
  const s = readBridgeSummary(row.diagnostics, 2);
  if (!s || !s.pass || !s.complete || !s.declassified) return false;
  const m = readMeter(row.meter);
  const operations = counted ? 7 : 6;
  return (
    !!m &&
    m.accepted === s.workerRecords &&
    m.dropped === 0 &&
    m.callbackErrors === 0 &&
    s.findings.length === 0 &&
    s.failedRules.length === 0 &&
    s.unavailableRules.length === 0 &&
    s.unsupported.length === 0 &&
    s.unavailableCounters === 0 &&
    s.projections.isolation === 'complete' &&
    s.projections.supervisor === 'complete' &&
    s.lostEvents === 0 &&
    s.refusedRecords === 0 &&
    s.unreadableEvents === 0 &&
    s.overflow === 0 &&
    s.workerRefused === 0 &&
    s.workerDropped === 0 &&
    s.workerImagesRefused === 0 &&
    s.workerElapsedUnavailable === 0 &&
    s.workerInterrupted === 0 &&
    s.operationsCounted === operations &&
    s.operationsTraced === operations &&
    s.elapsedRecords === operations &&
    s.workerElapsedMeasured === operations &&
    s.workerRecords === operations * 2 + (counted ? 10 : 0) &&
    s.workerWorkUnits === (counted ? 100_000 : 0) &&
    s.residencyEvents > 0 &&
    // Each operation contributes both a start and an end to the supervisor event count.
    s.supervisorEvents >= 2 * operations &&
    s.memoryPeakMaxBytes !== null &&
    s.memoryPeakMaxBytes > 0 &&
    s.memoryPeakMaxBytes <= GiB &&
    // Each end also writes a separate elapsed record.
    s.records >= s.workerRecords + s.supervisorEvents + s.residencyEvents + s.elapsedRecords &&
    s.records <= DIAGNOSTIC_LIMITS.events &&
    s.peakRetainedBytes > 0 &&
    s.peakRetainedBytes <= DIAGNOSTIC_LIMITS.bytes &&
    s.exportBytes > 0 &&
    s.exportBytes <= DIAGNOSTIC_LIMITS.pageBytes
  );
}

/** Exactly the expected cases, in order, and each one passed. */
export function checkResults(rows: readonly ResultRow[], payload: TrustedPayload): ResultsCheck {
  const expected = PROBE_CASES[payload];
  const passed = rows.filter((r) => r.pass).length;
  const base = { passed, total: rows.length, expected: expected.length };
  if (rows.length !== expected.length || rows.some((r, i) => r.case !== expected[i]))
    return { ok: false, reason: 'cases-mismatch', ...base };
  if (passed !== rows.length) return { ok: false, reason: 'case-failed', ...base };
  if (payload !== 'test' && !completeDiagnostics(rows[rows.length - 1], payload === 'synthetic'))
    return { ok: false, reason: 'diagnostics-incomplete', ...base };
  return { ok: true, reason: null, ...base };
}

/**
 * The guarded host plan of one probe. The executor, the envelope, the supervisor scope and the
 * reap are the shared ones of `host-run.ts`; this plan adds the probe configuration, command and
 * result check.
 */
export function probePlan(args: LiveArgs): HostRunPlan {
  const { payload } = args;
  const paths = (work: string) => ({
    results: join(work, 'results.json'),
    // The resident probe creates its store here and removes it at the end.
    store: join(work, 'state', 'probe-store.bin'),
  });
  return {
    prefix: 'xiso',
    namespace: PROBE_NAMESPACE,
    label: { payload },
    guards: hostGuards,
    seccomp: { path: resolve(args.seccomp), sha256: args.seccompSha256 },
    supervisorBundle: PROBE_ENTRIES[payload].name,
    afterEnvelope(ctx, port, report) {
      // The executor checks the profile and bundle bytes against these pins on open. The
      // acceptance harness also requires the same clean revision, image and runtime throughout.
      report.pins = {
        commit: ctx.commit,
        seccompSha256: ctx.input.seccompProfile.sha256,
        gateBundleSha256: ctx.built.gate.sha256,
        payloadBundleSha256: ctx.built.payload.sha256,
        imageId: ctx.input.imageId,
        node: port.nodeVersion(),
      };
    },
    configure: (ctx) => ({ name: 'probe-config.json', json: ctx.input }),
    fresh: (ctx) => [paths(ctx.work).results, paths(ctx.work).store],
    command: (ctx, config) =>
      supervisorCommand(payload, {
        node: ctx.node,
        probe: ctx.built[PROBE_ENTRIES[payload].name].file,
        config,
        store: paths(ctx.work).store,
        results: paths(ctx.work).results,
      }),
    timeoutMs: 240_000,
    quiet: false,
    collect: (ctx, status, port, report) => {
      const { results, store } = paths(ctx.work);
      const read = readResults(results, ctx.work);
      const checked = read.ok ? checkResults(read.rows, payload) : null;
      // The resident probe must have removed its store.
      const storeRemoved = payload === 'test' || !port.exists(store);
      report.results = read.ok ? 'read' : read.reason;
      report.cases = read.ok ? read.rows : [];
      report.check = checked;
      report.storeRemoved = storeRemoved;
      report.passed = checked?.passed ?? 0;
      report.total = checked?.total ?? 0;
      return status === 0 && checked?.ok === true && storeRemoved;
    },
    keep: null,
  };
}

async function main(): Promise<number> {
  const parsedArgs = parseLiveArgs(process.argv.slice(2));
  if (!parsedArgs.ok) {
    console.error(parsedArgs.reason === USAGE ? USAGE : `refused: ${parsedArgs.reason}\n${USAGE}`);
    return 2;
  }
  const { payload } = parsedArgs.value;
  const port = nodeHostPort(root, {
    build: (outDir) =>
      buildBundles(outDir, { probe: true, payload, testMeter: payload !== 'test' }),
    stage: (node, outDir) => {
      stageImage(node, outDir);
    },
  });
  return runHost(probePlan(parsedArgs.value), port);
}

// Runs only as the entry file, so a test can import the pure parts without a live run.
if (import.meta.main) process.exit(await main());
