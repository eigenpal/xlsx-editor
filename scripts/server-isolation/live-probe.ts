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
// One run uses a fresh namespace `xiso<6 letters or digits>`. It creates only: a work directory
// under the ignored `local/triage/server-isolation/`, one image tagged for the namespace, the
// transient units `<ns>.slice`, `<ns>-work.slice`, `<ns>-sup.scope` and the worker slices and
// containers that the executor makes. At the end it kills the namespace group, removes only
// containers with the namespace label and name, stops only `<ns>.slice`, removes only its image
// and its work files, and verifies each. It never touches another unit, container or image.
import { execFileSync, spawnSync } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { cpus, loadavg } from 'node:os';
import {
  closeSync,
  constants as fsConstants,
  existsSync,
  fstatSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  readSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import { hostCommand, toolEnvironment, toolPath } from '../../packages/server/src/isolation/host';
import { NAMESPACE_LABEL } from '../../packages/server/src/isolation/naming';
import {
  DEFAULT_PAYLOAD,
  PROBE_ENTRIES,
  type TrustedPayload,
  buildBundles,
  isTrustedPayload,
} from './build-bundles';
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
  // The run directory is no link, and the file sits directly in it.
  const dir = resolve(runDir);
  try {
    if (realpathSync(dir) !== dir) return { ok: false, reason: 'outside-run' };
  } catch {
    return { ok: false, reason: 'outside-run' };
  }
  if (dirname(resolve(path)) !== dir) return { ok: false, reason: 'outside-run' };
  let st;
  try {
    st = lstatSync(path);
  } catch {
    return { ok: false, reason: 'missing' };
  }
  if (!st.isFile()) return { ok: false, reason: 'not-regular' };
  if (st.size > MAX_RESULTS_BYTES) return { ok: false, reason: 'too-large' };
  let fd: number;
  try {
    fd = openSync(path, fsConstants.O_RDONLY | fsConstants.O_NOFOLLOW);
  } catch {
    return { ok: false, reason: 'not-regular' };
  }
  let text: string;
  try {
    if (!fstatSync(fd).isFile()) return { ok: false, reason: 'not-regular' };
    const buf = Buffer.alloc(MAX_RESULTS_BYTES + 1);
    let used = 0;
    for (;;) {
      const n = readSync(fd, buf, used, buf.length - used, null);
      if (n === 0) break;
      used += n;
      if (used > MAX_RESULTS_BYTES) return { ok: false, reason: 'too-large' };
    }
    text = buf.subarray(0, used).toString('utf8');
  } finally {
    closeSync(fd);
  }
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

function which(tool: string): string {
  return execFileSync('/usr/bin/which', [tool], { encoding: 'utf8' }).trim();
}

/** Refuse a busy or small host: high load, CPU pressure, little memory or missing delegation. */
function guards(): Record<string, boolean> {
  const mem =
    Number(/MemAvailable:\s+(\d+)/.exec(readFileSync('/proc/meminfo', 'utf8'))?.[1] ?? 0) * 1024;
  const pressure = Number(
    /some avg10=([\d.]+)/.exec(readFileSync('/proc/pressure/cpu', 'utf8'))?.[1] ?? 100
  );
  const uid = process.getuid?.() ?? -1;
  return {
    load: loadavg()[0] < cpus().length * 0.85,
    cpuPressure: pressure < 20,
    memory: mem >= 12 * GiB,
    node24: /^v24\./.test(execFileSync('node', ['--version'], { encoding: 'utf8' }).trim()),
    delegated: ['cpu', 'memory', 'pids'].every((c) =>
      readFileSync(
        `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service/cgroup.subtree_control`,
        'utf8'
      )
        .split(/\s+/)
        .includes(c)
    ),
    socket: existsSync(`/run/user/${uid}/docker.sock`),
  };
}

async function main(): Promise<number> {
  const parsedArgs = parseLiveArgs(process.argv.slice(2));
  if (!parsedArgs.ok) {
    console.error(parsedArgs.reason === USAGE ? USAGE : `refused: ${parsedArgs.reason}\n${USAGE}`);
    return 2;
  }
  const { seccomp: seccompPath, seccompSha256: seccompSha, payload } = parsedArgs.value;
  const g = guards();
  if (!Object.values(g).every(Boolean)) {
    console.log(JSON.stringify({ deferred: true, guards: g }));
    return 3;
  }
  const uid = process.getuid?.() ?? -1;
  const ns = `xiso${randomBytes(6)
    .toString('hex')
    .replace(/[^a-z0-9]/g, '')
    .slice(0, 6)}`;
  if (!PROBE_NAMESPACE.test(ns)) return 4;
  const work = join(root, 'local/triage/server-isolation', ns);
  if (existsSync(work)) return 4;
  mkdirSync(join(work, 'state'), { recursive: true, mode: 0o700 });
  const report: Record<string, unknown> = { namespace: 'fresh', payload, guards: g };
  const tag = `${ns}-worker:probe`;
  const input = {
    namespace: ns,
    containerTool: which('docker'),
    serviceTool: '/usr/bin/systemctl',
    busTool: '/usr/bin/busctl',
    containerSocket: `/run/user/${uid}/docker.sock`,
    userRuntimeDir: `/run/user/${uid}`,
    cgroupRoot: `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service`,
    stateDir: join(work, 'state'),
    imageId: '',
    seccompProfile: { path: resolve(seccompPath), sha256: seccompSha },
    gateBundle: { path: '', sha256: '' },
    payloadBundle: { path: '', sha256: '' },
  };
  // The harness client gets its own empty client configuration directory.
  mkdirSync(join(work, 'client'), { mode: 0o700 });
  const run = (tool: 'container' | 'service' | 'bus', args: string[], timeout = 120_000) => {
    const env = { ...toolEnvironment(tool, { ...input, profile: undefined } as never) };
    if (tool === 'container') env.DOCKER_CONFIG = join(work, 'client');
    return spawnSync(toolPath(tool, input as never), args, {
      env: { ...env },
      encoding: 'utf8',
      timeout,
      maxBuffer: 4 * 1024 * 1024,
    });
  };
  let code = 1;
  try {
    const built = await buildBundles(join(work, 'bundles'), {
      probe: true,
      payload,
      testMeter: payload !== 'test',
    });
    input.gateBundle = { path: built.gate.file, sha256: built.gate.sha256 };
    input.payloadBundle = { path: built.payload.file, sha256: built.payload.sha256 };
    stageImage(which('node'), join(work, 'image'));
    const b = run(
      'container',
      [
        'build',
        '--quiet',
        '--pull=false',
        '--file',
        join(work, 'image', 'Containerfile'),
        '--tag',
        tag,
        join(work, 'image'),
      ],
      300_000
    );
    const imageId = /sha256:[0-9a-f]{64}/.exec(String(b.stdout ?? ''))?.[0];
    if (b.status !== 0 || !imageId) throw new Error('image build failed');
    input.imageId = imageId;
    const config = validateExecutorConfig(input);
    if (!config.ok) throw new Error(`config ${config.reason}`);
    // The supervisor works in the namespace of this run only.
    if (config.value.namespace !== ns) throw new Error('namespace mismatch');
    // The run envelope: design section 6, exact limits.
    for (const [unit, limits] of [
      [`${ns}.slice`, { memoryBytes: 4 * GiB, cpuQuotaMicros: 400_000, tasks: 512 }],
      [`${ns}-work.slice`, { memoryBytes: 2 * GiB, cpuQuotaMicros: 200_000, tasks: 160 }],
    ] as const) {
      const c = hostCommand({ kind: 'start-slice', unit, limits });
      if (run('bus', [...c.args]).status !== 0) throw new Error('envelope');
    }
    const configPath = join(work, 'state', 'probe-config.json');
    writeFileSync(configPath, JSON.stringify(input), { mode: 0o600 });
    const resultsPath = join(work, 'results.json');
    // The resident probe creates its store here and removes it at the end.
    const storePath = join(work, 'state', 'probe-store.bin');
    if (existsSync(resultsPath) || existsSync(storePath)) throw new Error('stale run files');
    const command = supervisorCommand(payload, {
      node: which('node'),
      probe: built[PROBE_ENTRIES[payload].name].file,
      config: configPath,
      store: storePath,
      results: resultsPath,
    });
    const sup = spawnSync(
      '/usr/bin/systemd-run',
      [
        '--user',
        '--scope',
        '--quiet',
        '--collect',
        '--unit',
        `${ns}-sup.scope`,
        '--slice',
        `${ns}.slice`,
        '-p',
        'MemoryMax=1073741824',
        '-p',
        'MemorySwapMax=0',
        '-p',
        'TasksMax=128',
        '-p',
        'CPUWeight=20',
        '--nice=10',
        '--',
        ...command,
      ],
      {
        encoding: 'utf8',
        timeout: 240_000,
        env: {
          PATH: process.env.PATH ?? '/usr/bin:/bin',
          XDG_RUNTIME_DIR: input.userRuntimeDir,
          DBUS_SESSION_BUS_ADDRESS: `unix:path=${input.userRuntimeDir}/bus`,
        },
      }
    );
    report.supervisorExit = sup.status;
    const read = readResults(resultsPath, work);
    const checked = read.ok ? checkResults(read.rows, payload) : null;
    // The resident probe must have removed its store.
    const storeRemoved = payload === 'test' || !existsSync(storePath);
    report.results = read.ok ? 'read' : read.reason;
    report.cases = read.ok ? read.rows : [];
    report.check = checked;
    report.storeRemoved = storeRemoved;
    report.passed = checked?.passed ?? 0;
    report.total = checked?.total ?? 0;
    code = sup.status === 0 && checked?.ok === true && storeRemoved ? 0 : 1;
  } catch (e) {
    report.error = String((e as Error).message).slice(0, 200);
  } finally {
    report.reap = reap(ns, tag, uid, run);
    rmSync(join(work, 'state'), { recursive: true, force: true });
    rmSync(join(work, 'bundles'), { recursive: true, force: true });
    rmSync(join(work, 'image'), { recursive: true, force: true });
    rmSync(join(work, 'client'), { recursive: true, force: true });
    writeFileSync(join(work, 'report.json'), `${JSON.stringify(report, null, 1)}\n`, {
      mode: 0o600,
    });
    console.log(JSON.stringify(report, null, 1));
  }
  const clean = (report.reap as { clean: boolean }).clean;
  return clean ? code : 1;
}

/** Remove only what this namespace created, then verify. */
function reap(
  ns: string,
  tag: string,
  uid: number,
  run: (tool: 'container' | 'service' | 'bus', args: string[]) => ReturnType<typeof spawnSync>
): Record<string, unknown> {
  const parent = `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service/${ns}.slice`;
  if (existsSync(parent)) {
    try {
      writeFileSync(`${parent}/cgroup.kill`, '1');
    } catch {
      // The group may be gone already.
    }
  }
  const ids = String(
    run('container', [
      'container',
      'ls',
      '--all',
      '--quiet',
      '--no-trunc',
      '--filter',
      `label=${NAMESPACE_LABEL}=${ns}`,
    ]).stdout ?? ''
  )
    .split('\n')
    .filter((l) => /^[0-9a-f]{64}$/.test(l));
  let removed = 0;
  for (const id of ids) {
    const name = String(
      run('container', ['container', 'inspect', '--format', '{{.Name}}', id]).stdout ?? ''
    ).trim();
    if (
      new RegExp(`^/${ns}-w[1-9][0-9]*$`).test(name) &&
      run('container', ['container', 'rm', '--force', id]).status === 0
    )
      removed++;
  }
  run('service', ['--user', '--no-pager', 'stop', `${ns}.slice`]);
  run('container', ['image', 'rm', tag]);
  const units = String(
    run('service', [
      '--user',
      '--no-pager',
      'list-units',
      '--all',
      '--plain',
      '--no-legend',
      `${ns}.slice`,
      `${ns}-*`,
    ]).stdout ?? ''
  ).trim();
  const left = String(
    run('container', [
      'container',
      'ls',
      '--all',
      '--quiet',
      '--filter',
      `label=${NAMESPACE_LABEL}=${ns}`,
    ]).stdout ?? ''
  ).trim();
  const image = run('container', ['image', 'inspect', tag]).status === 0;
  const transient = existsSync(`/run/user/${uid}/systemd/transient`)
    ? execFileSync('/usr/bin/ls', [`/run/user/${uid}/systemd/transient`], { encoding: 'utf8' })
        .split('\n')
        .filter((f) => f === `${ns}.slice` || f.startsWith(`${ns}-`))
    : [];
  const clean =
    !existsSync(parent) && units === '' && left === '' && !image && transient.length === 0;
  return {
    removedContainers: removed,
    cgroupGone: !existsSync(parent),
    unitsLeft: units !== '',
    containersLeft: left !== '',
    imageLeft: image,
    transientLeft: transient.length,
    clean,
  };
}

// Runs only as the entry file, so a test can import the pure parts without a live run.
if (import.meta.main) process.exit(await main());
