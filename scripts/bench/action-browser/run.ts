// The browser cache calibration for workbook action performance task 5.2: it calibrates the
// charge of the measurer's advance cache (`AdvanceCache`) against the memory growth that a
// headless browser shows, and proves that its checks detect injected faults. The contract is
// `openspec/changes/workbook-action-performance/diagnostics.md`, "Calibrate browser memory".
//
//   bun scripts/bench/action-browser/run.ts [options]   (`--help` lists the options)
//
// The run, in order. Each session is a new headless browser with one page (`session.ts`), and
// every input is a synthetic text (`texts.ts`):
// 0. The reload guard control: a session whose page reloads must stop with `page-reloaded`.
// 1. The measurer check: the measurer's own cache instance answers cold, reused, reverse-order
//    and post-eviction reads with the advances that the runner reads from the font tables.
// 2. The noise phase: sessions of each cache setting, alternating, run the same ordered stages.
//    The largest same-setting difference gives the allowance (`deriveAllowance`), which is frozen
//    before any paired check. `--allowance` reads a frozen allowance and skips this phase.
// 3. The paired phase: enabled and bypassed sessions in ABBA order. Each stage compares the paired
//    growth with the charge: fill, repeated reads, a change, eviction twice, invalidation and
//    disposal, then a shared entry that two readers hold. Same-setting sessions of this phase
//    must stay within the frozen allowance, or the calibration is incomplete.
// 4. The faults: an uncharged retained buffer larger than the allowance, a pinned listener at
//    disposal, and a pinned listener in each reopen cycle. Each must fail its check.
// 5. The reopen phase: 100 or more cycles, in multiples of 10, of a new measurer and cache, then
//    their release, with a memory sample after each 10 cycles.
//
// A stopped session ends the run with a `run.stopped` gap that names its failure code
// (`FAILURE_CODES` in `calibration.ts`). A browser, session or page server that does not close
// adds a `run.cleanup` gap, and never hides the failure that came before it. Progress goes to stderr. The report goes to stdout: a summary, or the versioned JSON report with
// `--json`. The exit status is 0 only when the calibration is complete, every check passes, and
// every fault is detected; 1 for a failure or a gap; 2 for a usage error. The run never tries to
// exhaust memory: every count has a hard cap, each browser stops past 3 GiB
// (`scripts/hang/watchdog.ts`), and each step stops after `STEP_MS`.

import { existsSync, lstatSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { positive, readFlags, stopOnUsageError, UsageError } from '../args.ts';
import {
  allowanceDigest,
  calibratedKeyLength,
  CAPS,
  CHARGE_METHOD,
  CleanupError,
  deriveAllowance,
  FAULTS,
  FIXTURE,
  fixtureDigestOf,
  generationsOf,
  overall,
  ownerCharge,
  readAllowance,
  REOPEN_SAMPLE_EVERY,
  STAGES,
  withCleanup,
  type Allowance,
  type AllowanceWorkload,
  type CacheMode,
  type Check,
  type Growth,
  type SampleStage,
} from './calibration.ts';
import type { OwnerState, PageState } from './page/harness.ts';
import {
  faultCheck,
  faultRecordOf,
  growthOf,
  meanGrowthOf,
  noiseCheck,
  reopenChecksOf,
  sameWorkCheck,
  stagedChecks,
  type Samples,
} from './derive.ts';
import {
  checkRecord,
  REPORT_SCHEMA,
  REPORT_VERSION,
  validateReport,
  type CacheRecord,
  type MemoryRecord,
  type Report,
} from './report.ts';
import {
  CalibrationError,
  failureCode,
  fontBytes,
  inSession,
  startPageServer,
  summaryDiff,
  type MemoryReading,
} from './session.ts';
import { advancesFromFont, fontAdvances, MAX_TEXT_LENGTH, MIN_TEXT_LENGTH } from './texts.ts';

const ROOT = join(import.meta.dir, '../../..');
const MEASURER_SOURCE = join(ROOT, 'packages/core/src/layout/text/harfbuzz-measurer.ts');

/** The fixed workload of every run (`FIXTURE` in `calibration.ts`). */
const SEED = FIXTURE.seed;
const WARM_SEED = FIXTURE.warmSeed;
const CHECK_SEED = FIXTURE.checkSeed;
const REOPEN_READS = FIXTURE.reopenReads;
const REOPEN_EVERY = REOPEN_SAMPLE_EVERY;
const SHARED_READS = FIXTURE.sharedReads;

/** The largest allowance file that the run reads. */
const MAX_ALLOWANCE_FILE_BYTES = 4096;

/** The texts of the measurer check, for each face. */
const CHECK_TEXTS = 48;

export interface Options {
  readonly length: number;
  readonly entries: number;
  readonly noiseSessions: number;
  readonly testPairs: number;
  readonly cycles: number;
  readonly allowanceFile?: string;
  readonly writeAllowance?: string;
  readonly json: boolean;
  readonly heapSummary: boolean;
}

const USAGE = `Usage: bun scripts/bench/action-browser/run.ts [options]

  --length <n>             characters of each synthetic text (default 32;
                           ${MIN_TEXT_LENGTH} to ${MAX_TEXT_LENGTH})
  --entries <n>            entries of the fill and change stages (default 4000;
                           ${CAPS.entries.min} to ${CAPS.entries.max})
  --noise-sessions <n>     sessions of each setting in the noise phase
                           (default 3; ${CAPS.noiseSessions.min} to ${CAPS.noiseSessions.max})
  --pairs <n>              enabled and bypassed pairs in the paired phase
                           (default 2; ${CAPS.testPairs.min} to ${CAPS.testPairs.max})
  --cycles <n>             reopen cycles, a multiple of ${REOPEN_SAMPLE_EVERY} (default 100;
                           ${CAPS.cycles.min} to ${CAPS.cycles.max})
  --allowance <file>       use a frozen allowance and skip the noise phase
  --write-allowance <file> write the measured allowance; refuses an existing file
  --json                   print the versioned JSON report on stdout
  --heap-summary           a separate diagnostic run: the heap growth by
                           constructor of one fill, on stderr, with no verdict
  --help                   print this text

Each run needs Playwright's Chromium: bunx playwright install chromium`;

function inRange(name: string, value: number, range: { min: number; max: number }): number {
  if (value < range.min || value > range.max)
    throw new UsageError(`${name} takes ${range.min} to ${range.max}`);
  return value;
}

function multipleOf(name: string, value: number, step: number): number {
  // Each sample comes after a whole group of cycles, so every cycle is measured.
  if (value % step !== 0) throw new UsageError(`${name} takes a multiple of ${step}`);
  return value;
}

/**
 * Reads an allowance file: a regular file, not a link, of at most `MAX_ALLOWANCE_FILE_BYTES`.
 * Any other file stops the run with `allowance-invalid`, before its bytes are read.
 */
export function readAllowanceFile(file: string): unknown {
  let stat;
  try {
    stat = lstatSync(file);
  } catch {
    throw new CalibrationError('allowance-invalid');
  }
  if (!stat.isFile() || stat.isSymbolicLink() || stat.size > MAX_ALLOWANCE_FILE_BYTES)
    throw new CalibrationError('allowance-invalid');
  try {
    return JSON.parse(readFileSync(file, 'utf8'));
  } catch {
    throw new CalibrationError('allowance-invalid');
  }
}

/** The options, or undefined after `--help`. */
export function parseArgs(argv: readonly string[]): Options | undefined {
  const flags = readFlags(
    argv,
    {
      values: [
        '--length',
        '--entries',
        '--noise-sessions',
        '--pairs',
        '--cycles',
        '--allowance',
        '--write-allowance',
      ],
      switches: ['--json', '--heap-summary'],
    },
    USAGE
  );
  if (!flags) return undefined;
  const text = (flag: string) => {
    const v = flags.get(flag);
    return typeof v === 'string' ? v : undefined;
  };
  const allowanceFile = text('--allowance');
  const writeAllowance = text('--write-allowance');
  if (allowanceFile && writeAllowance)
    throw new UsageError('--allowance and --write-allowance cannot be combined');
  if (allowanceFile && flags.has('--noise-sessions'))
    throw new UsageError('--noise-sessions does nothing with a frozen --allowance');
  if (allowanceFile && !existsSync(resolve(allowanceFile)))
    throw new UsageError('--allowance: the file does not exist');
  if (writeAllowance) {
    const file = resolve(writeAllowance);
    if (existsSync(file))
      throw new UsageError(
        '--write-allowance: the file exists; a frozen allowance is never replaced'
      );
    if (!existsSync(dirname(file)))
      throw new UsageError('--write-allowance: the folder does not exist');
  }
  const heapSummary = flags.has('--heap-summary');
  if (
    heapSummary &&
    flags.size > 1 + (flags.has('--length') ? 1 : 0) + (flags.has('--entries') ? 1 : 0)
  )
    throw new UsageError('--heap-summary is a separate run: it takes only --length and --entries');
  return {
    length: inRange('--length', positive(flags, '--length', 32), {
      min: MIN_TEXT_LENGTH,
      max: MAX_TEXT_LENGTH,
    }),
    entries: inRange('--entries', positive(flags, '--entries', 4_000), CAPS.entries),
    noiseSessions: inRange(
      '--noise-sessions',
      positive(flags, '--noise-sessions', 3),
      CAPS.noiseSessions
    ),
    testPairs: inRange('--pairs', positive(flags, '--pairs', 2), CAPS.testPairs),
    cycles: multipleOf(
      '--cycles',
      inRange('--cycles', positive(flags, '--cycles', 100), CAPS.cycles),
      REOPEN_SAMPLE_EVERY
    ),
    allowanceFile,
    writeAllowance,
    json: flags.has('--json'),
    heapSummary,
  };
}

/** The limit of the measurer's advance cache, read from its source, so the two never drift. */
export function measurerCacheLimit(source = readFileSync(MEASURER_SOURCE, 'utf8')): number {
  const match = /const CACHE_LIMIT = ([0-9_]+);/.exec(source);
  if (!match) throw new Error('the measurer source has no CACHE_LIMIT');
  const limit = Number(match[1]!.replaceAll('_', ''));
  if (!Number.isSafeInteger(limit) || limit < 2) throw new Error('bad CACHE_LIMIT');
  return limit;
}

/** One sample of one session: its reading, the page state, and the shared entry state. */
interface Sample {
  readonly stage: SampleStage;
  readonly reading: MemoryReading;
  readonly state: PageState;
  /** Whether the watched shared entry is alive, at a shared release; else null. */
  readonly entryAlive: boolean | null;
}

/** The result of one staged session. */
interface StagedSession {
  readonly mode: CacheMode;
  /** The ordered stages, then the shared releases of an enabled session. */
  readonly samples: readonly Sample[];
  readonly peakBytes: number;
  readonly browserVersion: string;
  /** The producer's face id, which the calibrated keys hold. */
  readonly faceId: string;
}

/** The charge of a page state: each live owner once, by the versioned method. */
function chargeOf(
  state: PageState,
  limit: number,
  length: number,
  faceId: string
): { bytes: number; entries: number; exact: boolean } {
  const keyLength = calibratedKeyLength(faceId, length);
  let bytes = 0;
  let entries = 0;
  let exact = true;
  for (const o of state.owners as readonly OwnerState[]) {
    const { young, old } = generationsOf(o.inserted, limit);
    if (young + old !== o.size || o.hitAfterRotation) exact = false;
    bytes += ownerCharge(o.inserted, limit, length, keyLength);
    entries += o.size;
  }
  return { bytes, entries, exact };
}

const progress = (line: string) => console.error(line);

/** The ordered stages of one session, with an optional fault. */
async function stagedSession(
  base: string,
  options: Options,
  limit: number,
  mode: CacheMode,
  fault?: 'uncharged-buffer' | 'pinned-listener',
  bufferBytes = 0
): Promise<StagedSession> {
  const { length, entries: n } = options;
  const generation = Math.floor(limit / 2);
  const { value, peakBytes } = await inSession(base, limit, async (s) => {
    const samples: Sample[] = [];
    const sample = async (stage: SampleStage, entryAlive: boolean | null = null) => {
      const reading = await s.reading();
      samples.push({ stage, reading, state: await s.call('state'), entryAlive });
    };
    await s.call('warm', WARM_SEED, 3_000, length);
    await s.call('open', 'a', mode);
    await sample('baseline');
    await s.call('read', 'a', SEED, 0, n, length, 1);
    if (fault === 'uncharged-buffer') await s.call('injectUncharged', bufferBytes);
    await sample('fill');
    await s.call('read', 'a', SEED, 0, n, length, 2);
    await sample('repeat');
    await s.call('read', 'a', SEED, n, n, length, 1);
    await sample('change');
    await s.call('read', 'a', SEED, 2 * n, limit, length, 1);
    await sample('evict');
    await s.call('read', 'a', SEED, 2 * n + limit, generation, length, 1);
    await sample('evict-again');
    await s.call('release', 'a');
    await s.call('open', 'b', mode);
    await s.call('read', 'b', SEED + 1, 0, Math.floor(n / 2), length, 1);
    await sample('invalidate');
    if (fault === 'pinned-listener') await s.call('pinListener', 'b');
    await s.call('release', 'b');
    await sample('dispose');
    if (mode === 'enabled') {
      await s.call('open', 's', mode);
      await s.call('share', 's');
      await s.call('read', 's', SEED + 2, 0, SHARED_READS, length, 1);
      if (!(await s.call('watchEntry', 's', SEED + 2, 0, length)))
        throw new Error('the shared entry is not in the cache');
      // Each release keeps its reading: the reading collects garbage before the entry state.
      for (const stage of ['shared-first', 'shared-last'] as const) {
        await s.call('release', 's');
        const reading = await s.reading();
        const entryAlive = await s.call('entryAlive');
        samples.push({ stage, reading, state: await s.call('state'), entryAlive });
      }
    }
    return { samples, browserVersion: s.browserVersion, faceId: s.faceId };
  });
  return { mode, ...value, peakBytes };
}

/** The memory record of one sample, before its paired growth is known. */
function recordOf(
  id: string,
  mode: CacheMode,
  stage: MemoryRecord['stage'],
  sample: number,
  s: { reading: MemoryReading; state: PageState; entryAlive: boolean | null },
  first: MemoryReading,
  charge: { bytes: number; entries: number },
  peakBytes: number,
  allowance: number | null
): MemoryRecord {
  return {
    case: id,
    mode,
    stage,
    sample,
    chargedBytes: charge.bytes,
    entries: charge.entries,
    usedHeapBytes: s.reading.usedHeapBytes,
    backingStorageBytes: s.reading.backingStorageBytes,
    growthBytes: s.reading.totalBytes - first.totalBytes,
    pairedGrowthBytes: null,
    listeners: s.reading.listeners,
    windowListeners: s.reading.windowListeners,
    documentListeners: s.reading.documentListeners,
    nodes: s.reading.nodes,
    documents: s.reading.documents,
    entryAlive: s.entryAlive,
    peakProcessBytes: peakBytes,
    uncertaintyBytes: allowance,
  };
}

/** The memory records of one staged session, each sample once, by stage. */
function sessionRecords(
  id: string,
  session: StagedSession,
  options: Options,
  limit: number,
  allowance: number | null
): { records: MemoryRecord[]; samples: Map<SampleStage, MemoryRecord>; exact: boolean } {
  const first = session.samples[0]!.reading;
  let exact = true;
  const records = session.samples.map((s) => {
    const c = chargeOf(s.state, limit, options.length, session.faceId);
    exact &&= c.exact;
    return recordOf(id, session.mode, s.stage, 0, s, first, c, session.peakBytes, allowance);
  });
  return { records, samples: new Map(records.map((r) => [r.stage as SampleStage, r])), exact };
}

/**
 * The checks of one enabled session against a reference growth, derived from its records with
 * the validator's own functions (`stagedChecks`). Its records take their paired growth.
 */
function sessionChecks(
  enabled: { records: MemoryRecord[]; samples: Samples; exact: boolean },
  reference: Growth,
  allowance: number,
  options: Options,
  totals: { hits: number; mismatches: number }
): { checks: Check[]; records: MemoryRecord[] } {
  const result = stagedChecks({
    samples: enabled.samples,
    reference,
    allowance,
    entries: options.entries,
    totals,
  });
  const checks = enabled.exact
    ? result.checks
    : [
        {
          id: 'model.generations',
          outcome: 'incomplete' as const,
          reason: 'model-mismatch',
          actual: 0,
          limit: 0,
        },
        ...result.checks,
      ];
  const records = enabled.records.map((r) =>
    (STAGES as readonly string[]).includes(r.stage)
      ? { ...r, pairedGrowthBytes: result.paired[r.stage as keyof Growth] }
      : r
  );
  return { checks, records };
}

/** The read counts of a session at its dispose sample. */
function cacheRecord(id: string, session: StagedSession, limit: number): CacheRecord {
  const t = session.samples.find((s) => s.stage === 'dispose')!.state.totals;
  return { case: id, owner: 'advance-cache', mode: session.mode, limit, ...t };
}

/** The growth of a session's ordered stages above its baseline. */
const growthOfSession = (session: StagedSession): Growth => {
  const base = session.samples[0]!.reading.totalBytes;
  return Object.fromEntries(
    STAGES.map((stage) => [
      stage,
      session.samples.find((s) => s.stage === stage)!.reading.totalBytes - base,
    ])
  ) as Growth;
};

/** The measurer check: the measurer's own cache against the font tables. */
async function measurerChecks(
  base: string,
  limit: number
): Promise<{ checks: Check[]; browserVersion: string; faceId: string }> {
  const faces = [
    { family: 'Liberation Sans', file: 'LiberationSans-Regular.ttf', seed: CHECK_SEED, length: 32 },
    {
      family: 'Liberation Mono',
      file: 'LiberationMono-Regular.ttf',
      seed: CHECK_SEED + 1,
      length: 17,
    },
  ] as const;
  const { value: run } = await inSession(base, limit, async (s) => {
    const out = [];
    for (const f of faces)
      out.push({
        face: f,
        result: await s.call('measurerCheck', {
          family: f.family,
          seed: f.seed,
          count: CHECK_TEXTS,
          length: f.length,
        }),
      });
    return { out, browserVersion: s.browserVersion, faceId: s.faceId };
  });
  const checks: Check[] = [];
  for (const { face, result } of run.out) {
    const id = face.family === 'Liberation Sans' ? 'measurer.sans' : 'measurer.mono';
    const font = fontAdvances(fontBytes(face.file));
    const expected = result.texts.map((t) => advancesFromFont(font, t));
    checks.push(
      compareAdvances(`${id}.cold`, result.coldAscending, expected),
      compareAdvances(`${id}.reused`, result.reusedAscending, expected),
      compareAdvances(`${id}.reverse`, result.coldDescending, expected),
      compareAdvances(`${id}.after-eviction`, [result.afterEviction], [expected[0]!]),
      result.reusedIdentical.every(Boolean)
        ? { id: `${id}.hit`, outcome: 'pass', reason: 'same-array', actual: 1, limit: 1 }
        : { id: `${id}.hit`, outcome: 'fail', reason: 'no-hit', actual: 0, limit: 1 },
      result.keptAfterFew
        ? { id: `${id}.kept`, outcome: 'pass', reason: 'same-array', actual: 1, limit: 1 }
        : { id: `${id}.kept`, outcome: 'fail', reason: 'evicted-early', actual: 0, limit: 1 },
      result.replacedAfterMany
        ? { id: `${id}.evicted`, outcome: 'pass', reason: 'new-array', actual: 1, limit: 1 }
        : { id: `${id}.evicted`, outcome: 'fail', reason: 'not-evicted', actual: 0, limit: 1 }
    );
    // The control: one changed expected value must make the comparison fail.
    const altered = expected.map((a) => [...a]);
    altered[0]![0]! += 1 / 2048;
    const control = compareAdvances(`${id}.control`, result.coldAscending, altered);
    checks.push(
      control.outcome === 'fail'
        ? { id: `${id}.control`, outcome: 'pass', reason: 'detected', actual: 1, limit: 1 }
        : { id: `${id}.control`, outcome: 'fail', reason: 'insensitive', actual: 0, limit: 1 }
    );
  }
  return { checks, browserVersion: run.browserVersion, faceId: run.faceId };
}

/** Compares advances exactly: the measurer's answer and the font tables give the same doubles. */
export function compareAdvances(
  id: string,
  actual: readonly (readonly number[])[],
  expected: readonly (readonly number[])[]
): Check {
  let wrong = 0;
  if (actual.length !== expected.length) wrong = Math.max(actual.length, expected.length);
  else
    actual.forEach((a, i) => {
      const e = expected[i]!;
      if (a.length !== e.length || a.some((x, j) => x !== e[j])) wrong += 1;
    });
  return wrong === 0
    ? { id, outcome: 'pass', reason: 'equal', actual: 0, limit: 0 }
    : { id, outcome: 'fail', reason: 'wrong-advance', actual: wrong, limit: 0 };
}

/**
 * The control of the reload guard: a session whose page reloads must stop with `page-reloaded`,
 * and never read the empty owner list of the new page as a result.
 */
async function reloadGuardCheck(base: string, limit: number, length: number): Promise<Check> {
  try {
    await inSession(base, limit, async (s) => {
      await s.call('open', 'a', 'enabled');
      await s.reloadPage();
      await s.call('read', 'a', SEED, 0, 1, length, 1);
    });
  } catch (error) {
    const code = failureCode(error);
    return code === 'page-reloaded'
      ? { id: 'session.reload-guard', outcome: 'pass', reason: 'detected', actual: 1, limit: 1 }
      : { id: 'session.reload-guard', outcome: 'fail', reason: code, actual: 0, limit: 1 };
  }
  return {
    id: 'session.reload-guard',
    outcome: 'fail',
    reason: 'insensitive',
    actual: 0,
    limit: 1,
  };
}

/** One reopen sample: the reading and the page state after a whole group of cycles. */
interface ReopenSample {
  readonly reading: MemoryReading;
  readonly state: PageState;
}

/** The reopen session: cycles of a new measurer and cache, sampled every `REOPEN_EVERY`. */
async function reopenSession(
  base: string,
  options: Options,
  limit: number,
  pin: boolean
): Promise<{ samples: ReopenSample[]; peakBytes: number; faceId: string }> {
  const { value, peakBytes } = await inSession(base, limit, async (s) => {
    await s.call('warm', WARM_SEED, 3_000, options.length);
    const samples: ReopenSample[] = [];
    const sample = async () => {
      const reading = await s.reading();
      samples.push({ reading, state: await s.call('state') });
    };
    await sample();
    for (let cycle = 1; cycle <= options.cycles; cycle += 1) {
      const size = await s.call('reopenCycle', SEED + 3, REOPEN_READS, options.length, pin);
      // A cycle that held fewer entries than it read did no reopen work: stop the run.
      if (size !== reopenCycleSize(limit)) throw new CalibrationError('reopen-idle');
      if (cycle % REOPEN_EVERY === 0) await sample();
    }
    return { samples, faceId: s.faceId };
  });
  return { ...value, peakBytes };
}

/** The entries that one reopen cycle holds before its release: each new text, up to the limit. */
export function reopenCycleSize(limit: number): number {
  const { young, old } = generationsOf(REOPEN_READS, limit);
  return young + old;
}

/** The memory records of a reopen session, one for each sample, in order. */
function reopenRecords(
  id: string,
  r: { samples: ReopenSample[]; peakBytes: number; faceId: string },
  options: Options,
  limit: number,
  allowance: number
): MemoryRecord[] {
  const first = r.samples[0]!.reading;
  return r.samples.map((s, i) =>
    recordOf(
      id,
      'enabled',
      'reopen',
      i,
      { ...s, entryAlive: null },
      first,
      chargeOf(s.state, limit, options.length, r.faceId),
      r.peakBytes,
      allowance
    )
  );
}

/** The source revision, and whether the worktree has changes. */
function revision(): { sourceRevision: string; dirty: boolean } {
  const git = (...args: string[]) =>
    Bun.spawnSync(['git', ...args], { cwd: ROOT, stdout: 'pipe', stderr: 'ignore' })
      .stdout.toString()
      .trim();
  const sourceRevision = git('rev-parse', 'HEAD');
  return {
    sourceRevision: /^[0-9a-f]{7,64}$/.test(sourceRevision) ? sourceRevision : '0000000',
    dirty: git('status', '--porcelain').length > 0,
  };
}

/** The separate diagnostic run: the heap growth by constructor of one fill, on stderr. */
async function heapSummaryRun(base: string, options: Options, limit: number): Promise<void> {
  await inSession(base, limit, async (s) => {
    await s.call('warm', WARM_SEED, 3_000, options.length);
    await s.call('open', 'a', 'enabled');
    const before = await s.heapSummary();
    await s.call('read', 'a', SEED, 0, options.entries, options.length, 1);
    const after = await s.heapSummary();
    console.error(`heap growth by constructor, ${options.entries} entries (diagnostic only):`);
    console.error(summaryDiff(before, after).join('\n'));
  });
}

/** Runs the whole calibration and returns its validated report. */
export async function runCalibration(options: Options): Promise<Report> {
  if (options.heapSummary) throw new UsageError('--heap-summary is a separate run');
  const limit = measurerCacheLimit();
  const { base, server } = await startPageServer();
  const checks: Check[] = [];
  const memory: MemoryRecord[] = [];
  const cache: CacheRecord[] = [];
  const faults: Report['faults'][number][] = [];
  let browserVersion = '0';
  let allowance: Allowance | null = null;
  let allowanceSource: Report['allowance']['source'] = 'none';
  let keyLength = 0;
  let stopped: { error: unknown } | null = null;
  try {
    progress('reload guard');
    checks.push(await reloadGuardCheck(base, limit, options.length));
    progress('measurer check');
    const measured = await measurerChecks(base, limit);
    checks.push(...measured.checks);
    browserVersion = measured.browserVersion;
    // The workload that the allowance belongs to: the fixture dimensions and the key length of
    // the producer's face, which is the first face of each session.
    const workload: AllowanceWorkload = {
      textLength: options.length,
      entries: options.entries,
      limit,
      keyLength: calibratedKeyLength(measured.faceId, options.length),
    };
    keyLength = workload.keyLength;
    const sameFace = (session: StagedSession) => {
      if (session.faceId !== measured.faceId) throw new CalibrationError('internal');
      return session;
    };

    if (options.allowanceFile) {
      const file = readAllowanceFile(options.allowanceFile);
      try {
        allowance = readAllowance(file, { browserVersion, workload });
      } catch {
        throw new CalibrationError('allowance-invalid');
      }
      allowanceSource = 'file';
    } else {
      const noise: Record<CacheMode, StagedSession[]> = { enabled: [], bypassed: [] };
      for (let i = 0; i < options.noiseSessions; i += 1)
        for (const mode of (i % 2 === 0
          ? ['enabled', 'bypassed']
          : ['bypassed', 'enabled']) as CacheMode[]) {
          progress(`noise ${mode} ${i + 1}/${options.noiseSessions}`);
          noise[mode].push(sameFace(await stagedSession(base, options, limit, mode)));
        }
      const result = deriveAllowance({
        enabled: noise.enabled.map(growthOfSession),
        bypassed: noise.bypassed.map(growthOfSession),
        workload,
        browserVersion,
      });
      if (result.status === 'frozen') {
        allowance = result.allowance;
        allowanceSource = 'measured';
        if (options.writeAllowance)
          try {
            writeFileSync(options.writeAllowance, `${JSON.stringify(allowance, null, 2)}\n`, {
              flag: 'wx',
            });
          } catch {
            throw new CalibrationError('allowance-write');
          }
      } else
        checks.push({
          id: 'allowance',
          outcome: 'incomplete',
          reason: 'noise-too-high',
          actual: result.maxNoiseBytes ?? Number.NaN,
          limit: Number.NaN,
        });
    }

    if (allowance) {
      // The allowance is frozen from here on: no later step reads the noise sessions.
      const frozen = allowance.allowanceBytes;
      progress(`allowance frozen at ${frozen} bytes`);
      const enabledGrowths: Growth[] = [];
      const bypassedGrowths: Growth[] = [];
      for (let pair = 0; pair < options.testPairs; pair += 1) {
        const order: CacheMode[] =
          pair % 2 === 0 ? ['enabled', 'bypassed'] : ['bypassed', 'enabled'];
        const got: Partial<Record<CacheMode, StagedSession>> = {};
        for (const mode of order) {
          progress(`paired ${mode} ${pair + 1}/${options.testPairs}`);
          got[mode] = sameFace(await stagedSession(base, options, limit, mode));
        }
        const id = `pair${pair + 1}`;
        const enabled = sessionRecords(`${id}.enabled`, got.enabled!, options, limit, frozen);
        const bypassed = sessionRecords(`${id}.bypassed`, got.bypassed!, options, limit, frozen);
        const cacheEnabled = cacheRecord(`${id}.enabled`, got.enabled!, limit);
        const cacheBypassed = cacheRecord(`${id}.bypassed`, got.bypassed!, limit);
        const result = sessionChecks(
          enabled,
          growthOf(bypassed.samples),
          frozen,
          options,
          cacheEnabled
        );
        checks.push(...result.checks.map((c) => ({ ...c, id: `${id}.${c.id}` })));
        // The same action in both settings: the same measurer calls, in the same order.
        checks.push(
          sameWorkCheck(`${id}.same-work`, cacheEnabled.producerCalls, cacheBypassed.producerCalls)
        );
        memory.push(...result.records, ...bypassed.records);
        cache.push(cacheEnabled, cacheBypassed);
        enabledGrowths.push(growthOf(enabled.samples));
        bypassedGrowths.push(growthOf(bypassed.samples));
      }
      // The frozen allowance stays as it is. Same-setting sessions of the paired phase that differ
      // by more than it show that the noise phase missed noise: the calibration is incomplete.
      checks.push(noiseCheck(enabledGrowths, bypassedGrowths, frozen));
      const reference = meanGrowthOf(bypassedGrowths);
      const bufferBytes = 2 * frozen + 64 * 1024;
      for (const fault of ['uncharged-buffer', 'pinned-listener'] as const) {
        progress(`fault ${fault}`);
        const s = sameFace(
          await stagedSession(base, options, limit, 'enabled', fault, bufferBytes)
        );
        const id = `fault.${fault}`;
        const records = sessionRecords(id, s, options, limit, frozen);
        const c = cacheRecord(id, s, limit);
        const result = sessionChecks(records, reference, frozen, options, c);
        faults.push(faultRecordOf(fault, result.checks));
        memory.push(...result.records);
        cache.push(c);
      }
      for (const pin of [false, true]) {
        progress(pin ? 'fault reopen-listener' : `reopen ${options.cycles} cycles`);
        const r = await reopenSession(base, options, limit, pin);
        const records = reopenRecords(
          pin ? 'fault.reopen-listener' : 'reopen',
          r,
          options,
          limit,
          frozen
        );
        memory.push(...records);
        const result = reopenChecksOf(records, options.cycles, frozen);
        if (pin) faults.push(faultRecordOf('reopen-listener', result));
        else checks.push(...result);
      }
      for (const f of faults) checks.push(faultCheck(f));
    }
  } catch (error) {
    stopped = { error };
  }
  // The page server closes in every path. A failed close is a gap of its own, after the gap of
  // any failure that came before it, so neither hides the other.
  let cleanupFailed = false;
  try {
    await server.close();
  } catch {
    cleanupFailed = true;
  }
  if (stopped) {
    // A stopped session ends the run with a gap that names its code, never a partial pass.
    const { error } = stopped;
    const code =
      error instanceof CleanupError ? (error.prior ?? 'cleanup-failed') : failureCode(error);
    if (error instanceof CleanupError) cleanupFailed = true;
    progress(`stopped: ${code}`);
    checks.push({ id: 'run.stopped', outcome: 'incomplete', reason: code, actual: 1, limit: 0 });
  }
  if (cleanupFailed) {
    progress('stopped: cleanup-failed');
    checks.push({
      id: 'run.cleanup',
      outcome: 'incomplete',
      reason: 'cleanup-failed',
      actual: 1,
      limit: 0,
    });
  }
  const report = {
    schema: REPORT_SCHEMA,
    version: REPORT_VERSION,
    run: {
      ...revision(),
      engine: 'chromium',
      browserVersion,
      instrumentation: 'calibration-page',
      fixture: 'synthetic-texts',
      fixtureDigest: fixtureDigestOf(options.length, options.entries),
      seed: SEED,
      viewport: [FIXTURE.viewport[0], FIXTURE.viewport[1]],
      warmTexts: FIXTURE.warmTexts,
      textLength: options.length,
      keyLength,
      entries: options.entries,
      limit,
      noiseSessions: allowanceSource === 'measured' ? options.noiseSessions : 0,
      testPairs: options.testPairs,
      cycles: options.cycles,
    },
    method: {
      id: CHARGE_METHOD.id,
      version: CHARGE_METHOD.version,
    },
    allowance: {
      source: allowanceSource,
      bytes: allowance?.allowanceBytes ?? null,
      maxNoiseBytes: allowance?.maxNoiseBytes ?? null,
      enabledSessions: allowance?.sessions.enabled ?? 0,
      bypassedSessions: allowance?.sessions.bypassed ?? 0,
      digest: allowance ? allowanceDigest(allowance) : null,
    },
    memory,
    cache,
    checks: checks.map(checkRecord),
    faults,
    outcome: overall(checks),
  } as const;
  return validateReport(report);
}

/** The summary of a report, for a reader. */
export function summary(report: Report): string[] {
  const lines = [
    `## Browser cache calibration: ${report.outcome}`,
    '',
    `Browser ${report.run.browserVersion}, charge method ${report.method.id} v${report.method.version}.`,
    `Allowance: ${report.allowance.bytes ?? 'none'} bytes (${report.allowance.source}), ` +
      `largest same-setting difference ${report.allowance.maxNoiseBytes ?? 'none'} bytes.`,
    '',
    '| Check | Outcome | Reason | Actual | Limit |',
    '| --- | --- | --- | --: | --: |',
  ];
  for (const c of report.checks)
    lines.push(`| ${c.id} | ${c.outcome} | ${c.reason} | ${c.actual ?? '-'} | ${c.limit ?? '-'} |`);
  lines.push('', 'Faults:');
  for (const f of report.faults)
    lines.push(
      `- ${f.id}: ${f.detected ? 'detected' : 'NOT detected'} (${f.reasons.join(', ') || 'no failure'})`
    );
  return lines;
}

async function main(): Promise<void> {
  const options = parseArgs(process.argv.slice(2));
  if (!options) return;
  if (options.heapSummary) {
    const limit = measurerCacheLimit();
    const { base, server } = await startPageServer();
    // A failed close stops the command too, with the code of any failure before it.
    await withCleanup(() => heapSummaryRun(base, options, limit), [() => server.close()]);
    return;
  }
  const report = await runCalibration(options);
  console.log(options.json ? JSON.stringify(report, null, 2) : summary(report).join('\n'));
  process.exit(report.outcome === 'calibrated' ? 0 : 1);
}

/** A usage error prints its text; any other failure prints only its code (`FAILURE_CODES`). */
function stop(error: unknown): never {
  if (error instanceof UsageError) stopOnUsageError(error);
  console.error(stopMessage(error));
  process.exit(1);
}

/** The line of a stopped command: its code, after the code of any failure that came before. */
export function stopMessage(error: unknown): string {
  const prior = error instanceof CleanupError && error.prior ? `${error.prior}, then ` : '';
  return `calibration stopped: ${prior}${failureCode(error)}`;
}

if (import.meta.main) await main().catch(stop);

export { FAULTS };
