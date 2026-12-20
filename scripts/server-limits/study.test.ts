// The limits study entry (server-workbook-calculation task 1.4). ECMA-376 is silent on server
// resources: design section 6, "Resource limits and failure containment", makes them project
// decisions. Test-only. Every input is a tiny synthetic double in a new directory under the
// system temporary directory. No test opens an executor, starts a supervisor, runs a producer,
// or touches a cgroup, a container or a service.
//
// `runStudy` returns one boolean for every refusal. To show where a refusal stops, the tests
// count reads of `process.version`. The runtime guard reads it once. `createNodeProducerDeps`
// reads it once more when it makes the dependencies. The tests also set it to the node pin, so each guard is the only reason
// for its refusal. The executor tools and the pinned files point at paths that do not exist, so
// a broken guard still stops at the pin check and never reaches the host.
import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  existsSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  realpathSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildStudyBundles } from '../server-isolation/build-bundles';
import {
  DESIGN_ENVELOPE,
  MAX_STUDY_CONFIG_BYTES,
  STUDY_KINDS,
  type StudyPins,
  type StudyRunConfig,
  checkStudyConfig,
  expectedSliceFiles,
  makeStudyConfig,
} from '../server-isolation/study-envelope';
import { CASE_IDS, CASE_OWNERS } from './cases';
import { LIMITS_EXECUTOR_LOWERING } from './failure-cases';
import { validPart } from './fixtures';
import type { GroupLimitsReading } from './outside';
import { resultRows } from './part';
import { REDUCED_WORKER_MEMORY_BYTES } from './payload';
import { LIMITS_PROFILE, PROFILE_ID, profileSha256 } from './profile';
import { checkedLimits, rowsFor, runStudy } from './study';

type Mutable = Record<string, unknown>;
const GiB = 1024 ** 3;
const MiB = 1024 ** 2;
const NS = 'xstuabc123';
/** A node pin in the configured format. The tests make `process.version` return it. */
const NODE_PIN = 'v24.0.0';
const ABSENT = '/nonexistent-xlsx-study-test';

// --- checkedLimits ---------------------------------------------------------------------------

const worker = (over: Partial<GroupLimitsReading> = {}): GroupLimitsReading => ({
  memoryMaxBytes: REDUCED_WORKER_MEMORY_BYTES,
  swapMaxBytes: 0,
  cpuQuotaMicros: 100_000,
  cpuPeriodMicros: 100_000,
  pidsMax: 64,
  ...over,
});

const slice = (part: 'parent' | 'work', unit: string) => ({
  unit,
  limits: { ...DESIGN_ENVELOPE[part] },
  files: { ...expectedSliceFiles(DESIGN_ENVELOPE[part]) },
});

/** Only the envelope of a configuration is read by `checkedLimits`. */
function envelopeConfig(): StudyRunConfig {
  return {
    envelope: { parent: slice('parent', `${NS}.slice`), work: slice('work', `${NS}-work.slice`) },
  } as unknown as StudyRunConfig;
}

function withFile(part: 'parent' | 'work', file: string, value: string | undefined) {
  const config = envelopeConfig() as unknown as {
    envelope: Record<string, { files: Record<string, string | undefined> }>;
  };
  if (value === undefined) delete config.envelope[part]!.files[file];
  else config.envelope[part]!.files[file] = value;
  return config as unknown as StudyRunConfig;
}

const CONTROLLERS = ['cpu', 'memory', 'pids'];

describe('checkedLimits', () => {
  test('keeps the parent and work readings and the reduced actual worker', () => {
    const controllers = ['memory', 'pids', 'cpu'];
    const got = checkedLimits(worker(), envelopeConfig(), controllers, 'clean');
    expect(got).toEqual({
      parent: { ...LIMITS_PROFILE.cgroup.parent },
      work: { ...LIMITS_PROFILE.cgroup.work },
      worker: {
        memoryMax: String(256 * MiB),
        swapMax: '0',
        cpuMax: '100000 100000',
        pidsMax: '64',
      },
      controllers: ['memory', 'pids', 'cpu'],
      reaped: 'clean',
    });
    // The record holds a copy of the controller list, never the caller's array.
    expect(got?.controllers).not.toBe(controllers);
    controllers.push('io');
    expect(got?.controllers).toEqual(['memory', 'pids', 'cpu']);
  });

  test('accepts an extra controller next to the three required ones', () => {
    expect(
      checkedLimits(worker(), envelopeConfig(), [...CONTROLLERS, 'io'], 'clean')
    ).not.toBeNull();
  });

  test('refuses a worker that did not run with the reduced memory limit', () => {
    // 64 MiB and 1 GiB pass the lowered preflight check, but the study lowers to exactly 256 MiB.
    for (const memoryMaxBytes of [
      null,
      0,
      64 * MiB,
      REDUCED_WORKER_MEMORY_BYTES - 1,
      REDUCED_WORKER_MEMORY_BYTES + 1,
      GiB,
    ]) {
      expect(
        checkedLimits(worker({ memoryMaxBytes }), envelopeConfig(), CONTROLLERS, 'clean')
      ).toBeNull();
    }
  });

  test('refuses each worker reading that drifts from the profile', () => {
    const drifts: Partial<GroupLimitsReading>[] = [
      { swapMaxBytes: null },
      { swapMaxBytes: 1 },
      { cpuQuotaMicros: null },
      { cpuQuotaMicros: 200_000 },
      { cpuPeriodMicros: null },
      { cpuPeriodMicros: 50_000 },
      { pidsMax: null },
      { pidsMax: 63 },
      { pidsMax: 65 },
    ];
    for (const drift of drifts) {
      expect(checkedLimits(worker(drift), envelopeConfig(), CONTROLLERS, 'clean')).toBeNull();
    }
  });

  test('refuses each parent and work file that drifts or is missing', () => {
    const drifted: Record<string, string> = {
      'memory.max': '1',
      'memory.swap.max': '1',
      'cpu.max': 'max 100000',
      'pids.max': '1',
    };
    for (const part of ['parent', 'work'] as const) {
      for (const [file, value] of Object.entries(drifted)) {
        expect(
          checkedLimits(worker(), withFile(part, file, value), CONTROLLERS, 'clean')
        ).toBeNull();
        expect(
          checkedLimits(worker(), withFile(part, file, undefined), CONTROLLERS, 'clean')
        ).toBeNull();
      }
    }
    // The parent and the work group hold different limits. Swapping them is a drift.
    const swapped = envelopeConfig() as unknown as { envelope: Record<string, unknown> };
    const parent = swapped.envelope.parent;
    swapped.envelope.parent = swapped.envelope.work;
    swapped.envelope.work = parent;
    expect(
      checkedLimits(worker(), swapped as unknown as StudyRunConfig, CONTROLLERS, 'clean')
    ).toBeNull();
  });

  test('refuses missing controllers and an unclean reap', () => {
    for (const controllers of [[], ['cpu', 'memory'], ['cpu', 'pids'], ['memory', 'pids']]) {
      expect(checkedLimits(worker(), envelopeConfig(), controllers, 'clean')).toBeNull();
    }
    for (const reaped of ['', 'unclean', 'Clean', 'clean ']) {
      expect(checkedLimits(worker(), envelopeConfig(), CONTROLLERS, reaped)).toBeNull();
    }
  });
});

// --- rowsFor ---------------------------------------------------------------------------------

const bothParts = (): Mutable[] => [validPart('limits-producer'), validPart('failure-producer')];

describe('rowsFor', () => {
  test('passes every case of two valid parts in the requested order', () => {
    expect(rowsFor(CASE_IDS, bothParts())).toEqual(CASE_IDS.map((c) => ({ case: c, pass: true })));
    const order = ['refusal', 'memory', 'queue', 'second-session'];
    expect(rowsFor(order, bothParts())).toEqual(order.map((c) => ({ case: c, pass: true })));
    expect(rowsFor(['memory'], bothParts().reverse())).toEqual([{ case: 'memory', pass: true }]);
    expect(rowsFor([], bothParts())).toEqual([]);
  });

  test('takes each row from the one part of its owner', () => {
    const parts = bothParts();
    for (const id of CASE_IDS) {
      const owned = parts.find((p) => p.owner === CASE_OWNERS[id])!;
      expect(rowsFor([id], parts)).toEqual(resultRows(owned, [id]));
    }
  });

  test('fails the cases of a missing owner and keeps the others', () => {
    const rows = rowsFor(CASE_IDS, [validPart('limits-producer')]);
    for (const row of rows) {
      expect(row.pass).toBe(
        CASE_OWNERS[row.case as (typeof CASE_IDS)[number]] === 'limits-producer'
      );
    }
    expect(rowsFor(CASE_IDS, []).every((r) => !r.pass)).toBe(true);
  });

  test('fails the cases of a repeated owner, even when both copies pass', () => {
    const parts = [...bothParts(), validPart('failure-producer')];
    for (const row of rowsFor(CASE_IDS, parts)) {
      expect(row.pass).toBe(
        CASE_OWNERS[row.case as (typeof CASE_IDS)[number]] === 'limits-producer'
      );
    }
  });

  test('fails an unknown or wrongly cased name, prototype keys included', () => {
    const odd = [
      'Memory',
      'MEMORY',
      'memory ',
      'unknown',
      '',
      '__proto__',
      'constructor',
      'toString',
    ];
    // A part without a known owner never stands for an unknown name.
    const parts = [...bothParts(), { owner: null }, { owner: undefined }];
    expect(rowsFor(odd, parts)).toEqual(odd.map((c) => ({ case: c, pass: false })));
  });

  test('fails a case that its owner part lacks, or a part with gaps', () => {
    const lacking = validPart('failure-producer');
    lacking.cases = (lacking.cases as Mutable[]).filter((c) => c.id !== 'memory');
    expect(rowsFor(['memory', 'cpu'], [validPart('limits-producer'), lacking])).toEqual([
      { case: 'memory', pass: false },
      { case: 'cpu', pass: true },
    ]);
    // A case row in the part of another owner does not count.
    const misplaced = validPart('limits-producer');
    (misplaced.cases as Mutable[]).push(
      (validPart('failure-producer').cases as Mutable[]).find((c) => c.id === 'memory')!
    );
    expect(rowsFor(['memory'], [misplaced, lacking])).toEqual([{ case: 'memory', pass: false }]);
    const unclean = { ...validPart('limits-producer'), supervisorReap: 'unclean' };
    expect(rowsFor(['queue'], [unclean, validPart('failure-producer')])).toEqual([
      { case: 'queue', pass: false },
    ]);
  });

  test('does not change its inputs', () => {
    const parts = bothParts();
    const before = JSON.stringify(parts);
    const cases = ['cleanup', 'memory'];
    rowsFor(cases, parts);
    expect(JSON.stringify(parts)).toBe(before);
    expect(cases).toEqual(['cleanup', 'memory']);
  });
});

// --- runStudy --------------------------------------------------------------------------------

let base = '';
let versionReads = 0;
let restoreVersion: (() => void) | null = null;

/** Make `process.version` return `value` and count each read. */
function setNodeVersion(value: string): void {
  const own = Object.getOwnPropertyDescriptor(process, 'version');
  Object.defineProperty(process, 'version', {
    configurable: true,
    get: () => {
      versionReads++;
      return value;
    },
  });
  restoreVersion = () => {
    if (own) Object.defineProperty(process, 'version', own);
    else delete (process as { version?: string }).version;
  };
}

beforeEach(() => {
  base = realpathSync(mkdtempSync(join(tmpdir(), 'limits-study-')));
  versionReads = 0;
});

afterEach(() => {
  restoreVersion?.();
  restoreVersion = null;
  rmSync(base, { recursive: true, force: true });
});

const sha = (text: string) => createHash('sha256').update(text).digest('hex');
const pinPath = (name: string) => join(base, 'pins', name);

function studyConfig(): Mutable {
  const work = join(base, NS);
  const pins: StudyPins = {
    commit: 'a'.repeat(40),
    seccompSha256: sha('seccomp'),
    gateBundleSha256: sha('gate'),
    payloadBundleSha256: sha('payload'),
    imageId: `sha256:${'e'.repeat(64)}`,
    node: NODE_PIN,
  };
  const executor = {
    namespace: NS,
    containerTool: `${ABSENT}/container`,
    serviceTool: `${ABSENT}/service`,
    busTool: `${ABSENT}/bus`,
    containerSocket: `${ABSENT}/container.sock`,
    userRuntimeDir: '/run/user/4294967',
    cgroupRoot: `/sys/fs/cgroup${ABSENT}`,
    stateDir: join(work, 'state'),
    imageId: pins.imageId,
    seccompProfile: { path: pinPath('seccomp.json'), sha256: pins.seccompSha256 },
    gateBundle: { path: pinPath('gate.mjs'), sha256: pins.gateBundleSha256 },
    payloadBundle: { path: pinPath('payload.mjs'), sha256: pins.payloadBundleSha256 },
  };
  const config = makeStudyConfig({
    kind: 'limits',
    spec: STUDY_KINDS.limits,
    cases: ['memory', 'queue'],
    executor,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins,
    envelope: {
      parent: slice('parent', `${NS}.slice`),
      work: slice('work', `${NS}-work.slice`),
    },
    work,
  });
  return JSON.parse(JSON.stringify(config)) as Mutable;
}

const outputs = (c: Mutable) => c.outputs as StudyRunConfig['outputs'];
const executorOf = (c: Mutable) => c.executor as Mutable;
const pinsOf = (c: Mutable) => c.pins as Mutable;

/** Write the configuration file outside the run directory. */
function writeConfig(value: unknown): string {
  const file = join(base, 'study-config.json');
  writeFileSync(file, typeof value === 'string' ? value : JSON.stringify(value));
  return file;
}

/** Every path under `base` with its kind and bytes, to show that a refusal wrote nothing. */
function snapshot(): Record<string, string> {
  const out: Record<string, string> = {};
  const walk = (dir: string) => {
    for (const name of readdirSync(dir).sort()) {
      const path = join(dir, name);
      const st = lstatSync(path);
      const rel = path.slice(base.length);
      if (st.isDirectory()) {
        out[rel] = `dir ${st.mode}`;
        walk(path);
      } else if (st.isSymbolicLink()) out[rel] = 'link';
      else out[rel] = `file ${st.mode} ${sha(readFileSync(path, 'utf8'))}`;
    }
  };
  walk(base);
  return out;
}

/** Run the study on `file` and check that it refused and changed nothing under `base`. */
async function refuses(file: string): Promise<void> {
  const before = snapshot();
  expect(await runStudy(file)).toBe(false);
  expect(snapshot()).toEqual(before);
}

/** Make a run directory as the launcher leaves it, with no output in it. */
function runDirectory(c: Mutable): void {
  mkdirSync(executorOf(c).stateDir as string, { recursive: true });
}

describe('runStudy refuses without side effects', () => {
  test('the base configuration passes the launcher check, and its pins match nothing', () => {
    const c = studyConfig();
    expect(checkStudyConfig(c).ok).toBe(true);
    expect(pinsOf(c).node).not.toBe(process.version);
    for (const name of ['seccomp.json', 'gate.mjs', 'payload.mjs'])
      expect(existsSync(pinPath(name))).toBe(false);
  });

  test('an absent, empty, linked, oversized or non-file configuration', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    await refuses(join(base, 'absent.json'));
    await refuses(writeConfig(''));
    await refuses(base);
    // A link to a valid configuration is still refused: the reader never follows a link.
    const real = writeConfig(c);
    const link = join(base, 'link.json');
    symlinkSync(real, link);
    await refuses(link);
    const big = JSON.stringify(c);
    await refuses(writeConfig(big + ' '.repeat(MAX_STUDY_CONFIG_BYTES + 1 - big.length)));
    expect(versionReads).toBe(0);
  });

  test('a malformed configuration', async () => {
    setNodeVersion(NODE_PIN);
    runDirectory(studyConfig());
    const bad: unknown[] = [
      '{',
      'null',
      '[]',
      '"limits"',
      { ...studyConfig(), extra: true },
      { ...studyConfig(), schema: 'server-study-config/2' },
      { ...studyConfig(), kind: 'formula' },
      { ...studyConfig(), kind: '__proto__' },
      { ...studyConfig(), cases: [] },
      { ...studyConfig(), cases: ['queue', 'memory'] },
      { ...studyConfig(), cases: ['memory', 'memory'] },
      { ...studyConfig(), cases: ['Memory'] },
      { ...studyConfig(), limits: { ...(studyConfig().limits as Mutable), resultsBytes: 1 } },
    ];
    for (const value of bad) await refuses(writeConfig(value));
    expect(versionReads).toBe(0);
  });

  test('pins in a bad format or that disagree with the executor', async () => {
    setNodeVersion(NODE_PIN);
    runDirectory(studyConfig());
    const variants: [string, string][] = [
      ['commit', 'A'.repeat(40)],
      ['commit', 'a'.repeat(39)],
      ['node', 'v26.0.0'],
      ['node', 'v24.0'],
      ['imageId', `sha256:${'f'.repeat(64)}`],
      ['seccompSha256', 'f'.repeat(64)],
      ['gateBundleSha256', sha('other')],
      ['payloadBundleSha256', sha('gate')],
    ];
    for (const [name, value] of variants) {
      const c = studyConfig();
      pinsOf(c)[name] = value;
      await refuses(writeConfig(c));
    }
    const missing = studyConfig();
    delete pinsOf(missing).commit;
    await refuses(writeConfig(missing));
    expect(versionReads).toBe(0);
  });

  test('a node pin that is not the running version', async () => {
    setNodeVersion('v24.0.1');
    const c = studyConfig();
    runDirectory(c);
    await refuses(writeConfig(c));
    expect(versionReads).toBe(1);
  });

  test('a profile digest that is not the current profile', async () => {
    setNodeVersion(NODE_PIN);
    for (const digest of ['0'.repeat(64), sha('profile')]) {
      const c = studyConfig();
      runDirectory(c);
      (c.profile as Mutable).sha256 = digest;
      expect(checkStudyConfig(c).ok).toBe(true);
      await refuses(writeConfig(c));
    }
    expect(versionReads).toBe(0);
  });

  test('an executor that names a profile lowering', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    executorOf(c).profile = JSON.parse(JSON.stringify(LIMITS_EXECUTOR_LOWERING));
    expect(checkStudyConfig(c).ok).toBe(true);
    await refuses(writeConfig(c));
    expect(versionReads).toBe(0);
  });

  test('outputs that exist already, and keeps their bytes', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    const file = writeConfig(c);
    const { evidence, results, store } = outputs(c);
    writeFileSync(evidence, 'prior evidence');
    await refuses(file);
    expect(existsSync(results)).toBe(false);
    rmSync(evidence);
    writeFileSync(results, 'prior results');
    await refuses(file);
    expect(existsSync(evidence)).toBe(false);
    writeFileSync(evidence, 'prior evidence');
    await refuses(file);
    expect(readFileSync(evidence, 'utf8')).toBe('prior evidence');
    expect(readFileSync(results, 'utf8')).toBe('prior results');
    expect(existsSync(store)).toBe(false);
    // Each refusal stopped at the output guard, after one version read, before the producer.
    expect(versionReads).toBe(3);
  });

  test('outputs outside the run directory', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    const moved = [
      { ...outputs(c), evidence: join(base, 'evidence.json') },
      { ...outputs(c), results: join(base, NS, 'other.json') },
      { ...outputs(c), store: join(base, NS, 'study-store.bin') },
    ];
    for (const out of moved) await refuses(writeConfig({ ...c, outputs: out }));
    expect(versionReads).toBe(0);
  });

  test('a store that exists already, and keeps its bytes', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    writeFileSync(outputs(c).store, 'prior store');
    await refuses(writeConfig(c));
    expect(readFileSync(outputs(c).store, 'utf8')).toBe('prior store');
    // The producer dependencies refuse the store before they are made. Nothing opened.
    expect(versionReads).toBe(1);
  });

  test('pinned files that are absent or differ from their pins', async () => {
    setNodeVersion(NODE_PIN);
    const c = studyConfig();
    runDirectory(c);
    const file = writeConfig(c);
    // Absent files: every file pin reads as unread.
    await refuses(file);
    expect(versionReads).toBe(2);
    // Two files match and one differs: the pin check still refuses before any case.
    mkdirSync(join(base, 'pins'));
    writeFileSync(pinPath('seccomp.json'), 'seccomp');
    writeFileSync(pinPath('payload.mjs'), 'payload');
    writeFileSync(pinPath('gate.mjs'), 'gate?');
    await refuses(file);
    expect(versionReads).toBe(4);
  });
});

// --- the study bundle ------------------------------------------------------------------------

describe('the study bundle', () => {
  test('exits nonzero with no configuration, writes nothing and prints nothing', async () => {
    const node = Bun.which('node');
    expect(node).not.toBeNull();
    const built = await buildStudyBundles(join(base, 'bundles'), 'limits');
    const run = join(base, 'run');
    mkdirSync(run);
    const link = join(run, 'study.mjs');
    symlinkSync(built.study.file, link);
    const before = snapshot();
    for (const args of [[built.study.file], [built.study.file, ''], [link]]) {
      const r = spawnSync(node!, args, {
        cwd: run,
        env: { PATH: process.env.PATH ?? '' },
        encoding: 'utf8',
        timeout: 30_000,
        killSignal: 'SIGKILL',
      });
      expect(r.error).toBeUndefined();
      expect(r.signal).toBeNull();
      expect(r.status).toBe(1);
      expect(r.stdout).toBe('');
      expect(r.stderr).toBe('');
    }
    expect(snapshot()).toEqual(before);
  }, 120_000);
});
