// The supervisor of the live isolation probe (server-workbook-calculation, task 1.3). Test-only
// harness. `live-probe.ts` bundles it, starts it in its own scope inside the run envelope, and
// reaps everything afterwards. It runs tiny, bounded, synthetic jobs only. It records numbers and
// fixed codes, never a path, an identifier or worker output.
//
//   node probe-supervisor.mjs <config.json> <results.json>
import { readFileSync, writeFileSync } from 'node:fs';
import type { ByteLinkHandlers } from '../../packages/server/src/isolation/byte-link';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import type {
  LinuxExecutorConfigInput,
  WorkerOutcome,
} from '../../packages/server/src/isolation/index';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../packages/server/src/isolation/staging';
import {
  COUNT_TARGET,
  DENY_ALL_EXPECTED,
  TEST_MODE_AWAIT_CANCEL,
  TEST_MODE_COUNT,
  TEST_MODE_DENY,
  TEST_MODE_ECHO,
  TEST_MODE_IDLE,
  TEST_MODE_RESIDENT,
  TEST_MODE_SPIN,
} from '../../packages/server/src/isolation/test-payload';
import { isExecutorProof } from '../../packages/server/src/isolation/proof';
import type {
  OperationRecord,
  ResidentRecord,
  ResidentWorker,
} from '../../packages/server/src/isolation/resident';

type Row = { case: string; pass: boolean; [k: string]: unknown };
/**
 * A kill must stop the 1 second spin early: the run ends well before the spin would, and the
 * group CPU stays far below one second.
 */
const KILLED_BEFORE_MS = 700;
const KILLED_CPU_MICROS = 700_000;
const rows: Row[] = [];
const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

const runs = new Map<number, { checkFailures: readonly string[] }>();
/**
 * Test-only diagnosis: the first bytes of each attach client's error output, kept in the local
 * result file only. The executor itself discards this output.
 */
const clientErrors: string[] = [];

function createLinuxExecutor(input: LinuxExecutorConfigInput) {
  const config = validateExecutorConfig(input);
  if (!config.ok) return config;
  const host = createNodeHostRunner(config.value);
  const traced = {
    run: host.run,
    attach(id: string) {
      const a = host.attach(id);
      if (a === null) return null;
      let text = '';
      const slot = clientErrors.push('') - 1;
      a.onStderr((c) => {
        if (text.length < 600) {
          text += new TextDecoder().decode(c).slice(0, 600 - text.length);
          clientErrors[slot] = text;
        }
      });
      return a;
    },
  };
  return {
    ok: true as const,
    value: new LinuxExecutor(config.value, {
      host: traced,
      cgroupFs: createNodeCgroupFs(),
      files: createNodeStagingFiles(),
      clock: nodeClock,
      scheduler: nodeScheduler,
      arch: process.arch,
    }),
  };
}

function summary(o: WorkerOutcome): Record<string, unknown> {
  const r = o.record;
  return {
    checks: o.kind === 'refused' ? (runs.get(r.job)?.checkFailures ?? []) : [],
    kind: o.kind,
    code: o.kind === 'refused' ? o.reason : o.attribution,
    result: o.kind === 'exited' ? o.result : null,
    phase: r.phase,
    kill: r.kill,
    cleanup: r.cleanup,
    launchMs: r.launchMs === null ? null : Math.round(r.launchMs),
    runMs: r.runMs === null ? null : Math.round(r.runMs),
    cancelAckMs: r.cancelAckMs === null ? null : Math.round(r.cancelAckMs),
    cpuMicros: r.cpuMicros,
    memoryPeakBytes: r.memoryPeakBytes,
    oomKills: r.oomKills,
    pidsPeak: r.pidsPeak,
    stdoutBytes: r.stdoutBytes,
    stderrBytes: r.stderrBytes,
  };
}

function operationSummary(r: OperationRecord): Record<string, unknown> {
  return {
    status: r.status,
    kill: r.kill,
    phase: r.phase,
    result: r.result,
    cpuMicros: r.cpuMicros,
    jobCpuMicros: r.jobCpuMicros,
    cpuBudgetMicros: r.cpuBudgetMicros,
    elapsedMs: Math.round(r.elapsedMs),
    cancelAckMs: r.cancelAckMs === null ? null : Math.round(r.cancelAckMs),
    memoryPeakSampledBytes: r.memoryPeakSampledBytes,
    heapReportedBytes: r.heapReportedBytes,
  };
}

function residentSummary(r: ResidentRecord): Record<string, unknown> {
  return {
    state: r.state,
    operations: r.operations,
    residentCpuMicros: r.residentCpuMicros,
    sampledMemoryBytes: r.sampledMemoryBytes,
    workerMemoryPeakBytes: r.workerMemoryPeakBytes,
    heapReportedBytes: r.heapReportedBytes,
    pidsMaxEvents: r.pidsMaxEvents,
    pressure: r.pressure,
    attribution: r.attribution,
    cleanup: r.cleanup,
  };
}

async function resident(ex: LinuxExecutor): Promise<ResidentWorker> {
  const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!r.ok) throw new Error(`resident refused: ${r.reason}`);
  const ready = await r.value.ready;
  if (!ready.ok) throw new Error(`resident not ready: ${ready.reason}`);
  return r.value;
}

async function operate(
  w: ResidentWorker,
  job: number,
  attempt: number,
  cancel = false
): Promise<OperationRecord | string> {
  const r = await w.begin({ job, attempt });
  if (!r.ok) return r.reason;
  if (cancel) {
    for (let i = 0; i < 400 && w.record.operationPhase !== 'working'; i++) await sleep(10);
    r.value.cancel();
  }
  return r.value.settled;
}

async function job(ex: LinuxExecutor, n: number, mode: number) {
  const r = ex.launch({ job: n, attempt: 1, mode });
  if (!r.ok) throw new Error(`launch refused: ${r.reason}`);
  runs.set(n, r.value);
  return r.value;
}

async function working(run: { record: { phase: string } }): Promise<void> {
  for (let i = 0; i < 400 && run.record.phase !== 'working'; i++) await sleep(10);
}

async function main(): Promise<void> {
  const [configPath, resultsPath] = process.argv.slice(2);
  const input = JSON.parse(readFileSync(configPath, 'utf8')) as LinuxExecutorConfigInput;
  const record = (row: Row): void => {
    rows.push(row);
  };

  // Negative controls on the real host first: each must refuse before any worker starts.
  for (const [name, change, expected] of [
    ['wrong image', { imageId: `sha256:${'0'.repeat(64)}` }, 'image-mismatch'],
    [
      'wrong profile hash',
      { seccompProfile: { ...input.seccompProfile, sha256: '0'.repeat(64) } },
      'seccomp-incompatible',
    ],
    [
      'wrong bundle hash',
      { payloadBundle: { ...input.payloadBundle, sha256: '0'.repeat(64) } },
      'payload-mismatch',
    ],
    [
      'envelope expected lower than the kernel value',
      { profile: { envelope: { workMemoryBytes: 1024 * 1024 * 1024 } } },
      'envelope-mismatch',
    ],
  ] as const) {
    const made = createLinuxExecutor({ ...input, ...change } as LinuxExecutorConfigInput);
    if (!made.ok) {
      record({ case: `refuse: ${name}`, pass: false, config: made.reason });
      continue;
    }
    const opened = await made.value.open();
    const launched = made.value.launch({ job: 1, attempt: 1, mode: TEST_MODE_IDLE });
    record({
      case: `refuse: ${name}`,
      pass:
        !opened.ok &&
        opened.reason === expected &&
        !launched.ok &&
        launched.reason === 'isolation-unverified',
      open: opened.ok ? 'ok' : opened.reason,
    });
    await made.value.close();
  }

  const made = createLinuxExecutor(input);
  if (!made.ok) throw new Error(`config refused: ${made.reason}`);
  const ex = made.value;
  const opened = await ex.open();
  record({ case: 'open', pass: opened.ok, open: opened.ok ? opened.value : opened.reason });
  if (!opened.ok) return;

  const idle = await (await job(ex, 1, TEST_MODE_IDLE)).outcome;
  record({
    case: 'idle',
    pass:
      idle.kind === 'exited' &&
      idle.attribution === 'completed' &&
      idle.record.cleanup === 'verified',
    ...summary(idle),
  });

  const count = await (await job(ex, 2, TEST_MODE_COUNT)).outcome;
  record({
    case: 'count',
    pass: count.kind === 'exited' && count.result === COUNT_TARGET,
    ...summary(count),
  });

  const deny = await (await job(ex, 3, TEST_MODE_DENY)).outcome;
  record({
    case: 'deny inside the worker',
    pass: deny.kind === 'exited' && deny.result === DENY_ALL_EXPECTED,
    ...summary(deny),
  });

  // Echo 64 KiB through the payload link.
  const echoRun = await job(ex, 4, TEST_MODE_ECHO);
  await working(echoRun);
  const link = echoRun.openTransportLink();
  let echoed = 0;
  let linkError = false;
  const sent = new Uint8Array(65_536).map((_, i) => (i * 7) % 256);
  let same = true;
  const handlers: ByteLinkHandlers = {
    data: (c) => {
      for (let i = 0; i < c.length; i++) if (c[i] !== sent[echoed + i]) same = false;
      echoed += c.length;
    },
    drain: () => undefined,
    end: () => undefined,
    error: () => {
      linkError = true;
    },
  };
  link?.start(handlers);
  link?.write([sent], () => undefined);
  for (let i = 0; i < 400 && echoed < sent.length; i++) await sleep(10);
  link?.end();
  const echo = await echoRun.outcome;
  record({
    case: 'echo through the payload link',
    pass:
      link !== null &&
      same &&
      echoed === sent.length &&
      !linkError &&
      echo.kind === 'exited' &&
      echo.result === sent.length,
    echoed,
    ...summary(echo),
  });

  const cancelRun = await job(ex, 5, TEST_MODE_AWAIT_CANCEL);
  await working(cancelRun);
  cancelRun.cancel();
  const cancelled = await cancelRun.outcome;
  record({
    case: 'cancel acknowledged',
    pass: cancelled.kind === 'exited' && cancelled.attribution === 'cancelled',
    ...summary(cancelled),
  });

  const spinRun = await job(ex, 6, TEST_MODE_SPIN);
  await working(spinRun);
  spinRun.cancel();
  const spun = await spinRun.outcome;
  record({
    case: 'cancel not acknowledged',
    pass:
      spun.kind === 'exited' &&
      spun.attribution === 'cancel-timeout' &&
      spun.record.runMs !== null &&
      spun.record.runMs < KILLED_BEFORE_MS,
    ...summary(spun),
  });

  // Two workers at once, and a refused third.
  const a = await job(ex, 7, TEST_MODE_AWAIT_CANCEL);
  const b = await job(ex, 8, TEST_MODE_AWAIT_CANCEL);
  const third = ex.launch({ job: 9, attempt: 1, mode: TEST_MODE_IDLE });
  await working(a);
  await working(b);
  const both = a.record.state === 'released' && b.record.state === 'released';
  a.cancel();
  b.cancel();
  const [oa, ob] = await Promise.all([a.outcome, b.outcome]);
  record({
    case: 'two workers, third refused',
    pass:
      both &&
      !third.ok &&
      third.reason === 'worker-slots-full' &&
      oa.kind === 'exited' &&
      ob.kind === 'exited',
    third: third.ok ? 'launched' : third.reason,
    a: summary(oa),
    b: summary(ob),
  });

  const closeRun = await job(ex, 10, TEST_MODE_AWAIT_CANCEL);
  await working(closeRun);
  const closed = await closeRun.close();
  record({
    case: 'user close',
    pass:
      closed.kind === 'exited' &&
      closed.attribution === 'closed' &&
      closed.record.cleanup === 'verified',
    ...summary(closed),
  });

  // A resident worker: consecutive operations, outside readings, then a close.
  const rw = await resident(ex);
  const proof = await rw.ready;
  const proofLive = proof.ok && isExecutorProof(proof.value);
  const ops = [await operate(rw, 11, 1), await operate(rw, 15, 1), await operate(rw, 12, 1, true)];
  for (let i = 0; i < 20 && rw.record.sampledMemoryBytes === null; i++) await sleep(50);
  const during = rw.record;
  const rwOut = await rw.close();
  const asRecord = (o: OperationRecord | string): OperationRecord | null =>
    typeof o === 'string' ? null : o;
  const [o1, o2, o3] = ops.map(asRecord);
  record({
    case: 'resident operations',
    pass:
      proofLive &&
      o1?.status === 'completed' &&
      o1.result === COUNT_TARGET &&
      o2?.status === 'completed' &&
      o2.result === 15 &&
      o3?.status === 'cancelled' &&
      o3.cancelAckMs !== null &&
      during.residentCpuMicros !== null &&
      during.sampledMemoryBytes !== null &&
      rwOut.record.attribution === 'closed' &&
      rwOut.cleanup === 'verified' &&
      proof.ok &&
      !isExecutorProof(proof.value),
    operations: ops.map((o) => (typeof o === 'string' ? o : operationSummary(o))),
    during: residentSummary(during),
    after: residentSummary(rwOut.record),
  });

  const snap = ex.snapshot();
  const reaped = await ex.close();
  record({
    case: 'close',
    pass: reaped === 'clean' && snap.slotsPeak <= 2 && snap.killWriteFailures === 0,
    killWriteFailures: snap.killWriteFailures,
    reaped,
    slotsPeak: snap.slotsPeak,
    releases: snap.releases,
    exits: snap.exits,
    kills: snap.kills,
    cleanups: snap.cleanups,
  });

  // A lowered CPU budget: the CPU watchdog stops a short spin.
  const low = createLinuxExecutor({ ...input, profile: { budgets: { cpuMicros: 150_000 } } });
  if (!low.ok) throw new Error(low.reason);
  if ((await low.value.open()).ok) {
    const cpu = await (await job(low.value, 11, TEST_MODE_SPIN)).outcome;
    record({
      case: 'CPU budget',
      pass:
        cpu.kind === 'exited' &&
        cpu.attribution === 'cpu-budget' &&
        cpu.record.cpuMicros !== null &&
        cpu.record.cpuMicros < KILLED_CPU_MICROS &&
        cpu.record.runMs !== null &&
        cpu.record.runMs < KILLED_BEFORE_MS,
      ...summary(cpu),
    });
  } else {
    record({ case: 'CPU budget', pass: false, open: 'refused' });
  }
  if (low.value.ready) {
    // The CPU watchdog of one operation, and no budget back for a retry on another worker.
    const lw = await resident(low.value);
    const spun = await operate(lw, 14, 1);
    const lwOut = await lw.outcome;
    const lw2 = await resident(low.value);
    const retry = await operate(lw2, 14, 2);
    await lw2.close();
    record({
      case: 'resident CPU budget across attempts',
      pass:
        typeof spun !== 'string' &&
        spun.status === 'budget-exceeded' &&
        spun.kill === 'cpu-budget' &&
        spun.cpuMicros !== null &&
        spun.cpuMicros < KILLED_CPU_MICROS &&
        spun.elapsedMs < KILLED_BEFORE_MS &&
        low.value.snapshot().killWriteFailures === 0 &&
        lwOut.record.attribution === 'cpu-budget' &&
        lwOut.cleanup === 'verified' &&
        retry === 'job-budget-spent',
      operation: typeof spun === 'string' ? spun : operationSummary(spun),
      retry: typeof retry === 'string' ? retry : operationSummary(retry),
      after: residentSummary(lwOut.record),
    });
  }
  record({ case: 'close lowered executor', pass: (await low.value.close()) === 'clean' });

  // Idle expiry with a lowered idle limit.
  const idleEx = createLinuxExecutor({ ...input, profile: { budgets: { residentIdleMs: 500 } } });
  if (!idleEx.ok) throw new Error(idleEx.reason);
  if ((await idleEx.value.open()).ok) {
    const iw = await resident(idleEx.value);
    const iwOut = await iw.outcome;
    record({
      case: 'resident idle expiry',
      pass: iwOut.record.attribution === 'idle-expired' && iwOut.cleanup === 'verified',
      after: residentSummary(iwOut.record),
    });
  } else {
    record({ case: 'resident idle expiry', pass: false, open: 'refused' });
  }
  record({ case: 'close idle executor', pass: (await idleEx.value.close()) === 'clean' });

  rows.push({
    case: 'client error output (local diagnosis only)',
    pass: true,
    clientErrors: clientErrors.filter((t) => t !== ''),
  });
  writeFileSync(resultsPath, `${JSON.stringify(rows, null, 1)}\n`, { mode: 0o600 });
}

main().then(
  () => process.exit(0),
  (e: unknown) => {
    rows.push({
      case: 'harness',
      pass: false,
      error: String((e as Error)?.message ?? e).slice(0, 200),
    });
    try {
      writeFileSync(process.argv[3], `${JSON.stringify(rows, null, 1)}\n`, { mode: 0o600 });
    } finally {
      process.exit(1);
    }
  }
);
