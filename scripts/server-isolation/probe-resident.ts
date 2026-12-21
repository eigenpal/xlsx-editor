/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The resident data path probe of the production supervisor (server-workbook-calculation task
// 1.3). Test-only harness. It composes `createProductionSupervisor` over a real, opened
// `LinuxExecutor` and runs tiny, bounded, synthetic cases: activation with a live proof, a tiny
// echo, ordered edits, cancellation, bounded two-worker admission and confirmed worker exit and
// cleanup. It records numbers and fixed codes only: never a path, an identifier or a payload byte.
//
//   node probe-resident.mjs <executor-config.json> <store-file> <results.json> --payload echo|synthetic
//
// The executor configuration must pin the gate bundle and the capsule payload bundle that
// `--payload` names. The store file must not exist; the probe creates it with the tiny layout
// below and removes it at the end. The exit code is 0 only when every case passed.
import { writeFileSync } from 'node:fs';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import type { LinuxExecutorConfigInput } from '../../packages/server/src/isolation/index';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../packages/server/src/isolation/staging';
import {
  FileRegionStore,
  layoutFor,
  type RegionStore,
} from '../../packages/server/src/residency/region-store';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import {
  createProductionSupervisor,
  type ProductionSupervisorOptions,
} from '../../packages/server/src/supervisor/linux-port';
import type { CommandSink } from '../../packages/server/src/supervisor/supervisor-types';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { type BridgeOptions, createDiagnosticBridge } from '../server-diagnostics/bridge';

export type ProbePayload = 'echo' | 'synthetic';
export type Row = { readonly case: string; readonly pass: boolean; readonly [k: string]: unknown };

/** Tiny storage: the store file preallocates the whole layout, 4 MiB. */
export const PROBE_LIMITS = Object.freeze({
  residency: {
    activeStorageBytes: 1024 * 1024,
    idleStorageBytes: 256 * 1024,
    saveSlotBytes: 1024 * 1024,
    totalStorageBytes: 4 * 1024 * 1024,
    ioChunkBytes: 64 * 1024,
  },
  supervisor: { residentReserveBytes: 16 * 1024 * 1024, computeBytes: 8 * 1024 * 1024 },
});

/** Each wait of the probe ends within this time, so a hung case fails instead of blocking. */
export const CASE_TIMEOUT_MS = 10_000;
const ECHO_BYTES = 64;
const SESSIONS = [
  { tenant: 1, workbook: 1, session: 1 },
  { tenant: 2, workbook: 2, session: 2 },
  { tenant: 3, workbook: 3, session: 3 },
] as const;

/** What the probe needs. `main` supplies the real host; tests supply the in-memory host. */
export interface ProbeDeps {
  readonly executor: ProductionSupervisorOptions['executor'] & {
    close(): Promise<string>;
    snapshot(): { readonly slotsInUse: number; readonly slotsPeak: number };
  };
  readonly store: RegionStore;
  readonly payload: ProbePayload;
  /** Lower storage limits whose layout matches `store`. Defaults to `PROBE_LIMITS`. */
  readonly residency?: (typeof PROBE_LIMITS)['residency'];
  /**
   * The worker memory limit that the release barrier checks, for the diagnostic containment
   * check. Without it the diagnostics name the check as not made.
   */
  readonly memoryLimitBytes?: number;
  /** Diagnostic recorder caps and the blocked reader control. Tests only. */
  readonly bridge?: ReturnType<typeof createDiagnosticBridge>;
  readonly diagnostics?: Pick<BridgeOptions, 'maxEvents' | 'maxBytes' | 'blockedReader'>;
}

const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

async function waitFor(pred: () => boolean, ms = CASE_TIMEOUT_MS): Promise<boolean> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) return false;
    await sleep(5);
  }
  return true;
}

/** Synthetic bytes, generated here. */
function pattern(length: number, seed: number): Uint8Array {
  const out = new Uint8Array(length);
  for (let i = 0; i < length; i++) out[i] = (i * 31 + seed) & 0xff;
  return out;
}

interface Recorded {
  readonly sink: CommandSink;
  ended: { cause: string; invalidationsRetained: boolean; shutdown: boolean } | null;
  status: string | null;
  reason: string | null;
  bytes: number[];
  endedAt: number;
}

let endSeq = 0;

function sink(): Recorded {
  const r: Recorded = {
    ended: null,
    status: null,
    reason: null,
    bytes: [],
    endedAt: 0,
    sink: {
      async reply(reply) {
        r.status = reply.status;
        r.reason = reply.reason;
        for (;;) {
          const read = await reply.body.next();
          if (read.kind !== 'page') return;
          // Bounded: the echo is ECHO_BYTES and the edit channel bounds any reply.
          if (r.bytes.length < 1024) r.bytes.push(...read.page.bytes);
          read.page.release();
        }
      },
      ended(end) {
        r.ended = { ...end };
        r.endedAt = ++endSeq;
      },
    },
  };
  return r;
}

const same = (a: readonly number[], b: Uint8Array): boolean =>
  a.length === b.length && a.every((v, i) => v === b[i]);

/** Runs every case once and returns one row per case. It never throws for a failed case. */
export async function runResidentProbe(deps: ProbeDeps): Promise<Row[]> {
  const rows: Row[] = [];
  const events: SupervisorEvent[] = [];
  const record = (row: Row): void => {
    rows.push(row);
  };
  // Test-only diagnostics on the supervisor clock of the composer (`performance.now`). The sinks
  // never throw or wait. Verify both sources after the last operation.
  const diagnostics = deps.bridge ?? createDiagnosticBridge({ maxWorkers: 2, ...deps.diagnostics });
  const options: ProductionSupervisorOptions = {
    executor: deps.executor,
    store: deps.store,
    limits: { ...PROBE_LIMITS, residency: deps.residency ?? PROBE_LIMITS.residency },
    // The probe keeps no durable state outside the worker, so a handoff loses nothing.
    handoff: async () => ({ kind: 'handed-off' }),
    onEvent: (event) => {
      if (events.length < 4096) events.push(event);
      diagnostics.onEvent(event);
    },
    onResidencyEvent: diagnostics.onResidencyEvent,
  };
  const created = createProductionSupervisor(options);
  record({ case: 'compose', pass: created.ok, ...(created.ok ? {} : { reason: created.reason }) });
  if (!created.ok) return rows;
  const s = created.value;
  const [a, b, c] = SESSIONS;
  try {
    // 1. Activation: a live proof, a verified release and the first outside reading.
    const first = await s.open(a);
    const counters1 = s.counters().supervisor.events;
    record({
      case: 'activation',
      pass:
        first.ok &&
        first.value.mode === 'new' &&
        counters1.proofRejected === 0 &&
        counters1.proofReused === 0,
      mode: first.ok ? first.value.mode : first.residency,
    });

    // 2. A tiny echo: every byte back, through the transport and the gate link.
    const echo = sink();
    const body = pattern(ECHO_BYTES, 7);
    const sent = s.submit({ kind: 'echo', ...a, request: 1, revision: 1, body, sink: echo.sink });
    if (sent.ok) await waitFor(() => echo.ended !== null);
    record({
      case: 'tiny echo',
      pass: sent.ok && echo.ended?.cause === 'completed' && same(echo.bytes, body),
      cause: echo.ended?.cause ?? 'none',
      bytes: echo.bytes.length,
    });

    // 3. Ordered edits: two echoes on one session end in submission order.
    const e1 = sink();
    const e2 = sink();
    const s1 = s.submit({
      kind: 'echo',
      ...a,
      request: 2,
      revision: 1,
      body: pattern(16, 2),
      sink: e1.sink,
    });
    const s2 = s.submit({
      kind: 'echo',
      ...a,
      request: 3,
      revision: 1,
      body: pattern(16, 3),
      sink: e2.sink,
    });
    if (s1.ok && s2.ok) await waitFor(() => e1.ended !== null && e2.ended !== null);
    record({
      case: 'ordered edits',
      pass:
        e1.ended?.cause === 'completed' &&
        e2.ended?.cause === 'completed' &&
        e1.endedAt < e2.endedAt &&
        same(e1.bytes, pattern(16, 2)) &&
        same(e2.bytes, pattern(16, 3)),
    });

    // A real computation with a fixed amount of work. The previous edit and cancellation
    // cases cannot distinguish an attached work meter from one that always reports zero.
    if (deps.payload === 'synthetic') {
      const count = sink();
      const counted = s.submit({
        kind: 'compute',
        ...a,
        request: 6,
        revision: 1,
        sink: count.sink,
      });
      if (counted.ok) await waitFor(() => count.ended !== null);
      record({ case: 'counted work', pass: counted.ok && count.ended?.cause === 'completed' });
    }

    // 4. Cancellation. The synthetic payload waits at revision 2. Without a handler, a compute
    // is a typed refusal. Either way the worker stays resident and serves the next echo.
    const priorEvents = events.length;
    const calc = sink();
    const sc = s.submit({ kind: 'compute', ...a, request: 4, revision: 2, sink: calc.sink });
    if (sc.ok && deps.payload === 'synthetic') {
      // Cancel only after the executor confirmed the begin: the runner marks an operation active
      // before the begin resolves, so that gauge cannot tell delivery from an early cancel.
      await waitFor(() =>
        events.some(
          (e, i) => i >= priorEvents && e.kind === 'operation-began' && e.command === 'compute'
        )
      );
      s.cancel(a.session, 4);
    }
    if (sc.ok) await waitFor(() => calc.ended !== null);
    const after = sink();
    const sa = s.submit({
      kind: 'echo',
      ...a,
      request: 5,
      revision: 2,
      body: pattern(8, 5),
      sink: after.sink,
    });
    if (sa.ok) await waitFor(() => after.ended !== null);
    const expected = deps.payload === 'synthetic' ? 'cancelled' : 'refused';
    record({
      case: deps.payload === 'synthetic' ? 'cancellation' : 'unsupported compute',
      pass:
        calc.ended?.cause === expected &&
        (deps.payload === 'synthetic'
          ? calc.ended?.invalidationsRetained === true
          : calc.reason === 'unsupported') &&
        after.ended?.cause === 'completed' &&
        s.counters().supervisor.retires.lost === 0,
      cause: calc.ended?.cause ?? 'none',
    });

    // 5. Bounded admission: two workers at most. A third session needs a durable checkpoint of
    // an idle worker; without a checkpoint handler it is refused for capacity, losing nothing.
    const second = await s.open(b);
    const third = await s.open(c);
    const resident = s.counters();
    const slots = deps.executor.snapshot();
    const thirdOk =
      deps.payload === 'synthetic'
        ? third.ok && third.value.mode === 'new' && resident.residency.evictionsCompleted === 1
        : !third.ok &&
          third.residency === 'capacity' &&
          resident.residency.evictionsCompleted === 0;
    record({
      case: 'two-worker admission',
      pass:
        second.ok &&
        thirdOk &&
        resident.supervisor.peakResidents <= 2 &&
        resident.residency.peakResidentWorkers <= 2 &&
        slots.slotsPeak <= 2,
      third: third.ok ? third.value.mode : third.residency,
      peakResidents: resident.supervisor.peakResidents,
      slotsPeak: slots.slotsPeak,
    });

    // 6. Confirmed exit: a closed session's worker exits with verified cleanup. The newest
    // resident session is closed: the third one with a checkpoint handler, else the second.
    const target = deps.payload === 'synthetic' ? c : b;
    const before = events.filter((e) => e.kind === 'worker-retired').length;
    const closed = await s.closeSession(target.session);
    const retiredNow = events.filter((e) => e.kind === 'worker-retired').slice(before);
    const last = retiredNow.length === 1 ? retiredNow[0] : undefined;
    record({
      case: 'confirmed session exit',
      pass:
        closed.ok &&
        last !== undefined &&
        last.kind === 'worker-retired' &&
        last.cause === 'close' &&
        last.cleanup === 'verified' &&
        last.attribution === 'closed',
      cleanup: last?.kind === 'worker-retired' ? last.cleanup : 'none',
    });
  } catch (error) {
    record({
      case: 'harness',
      pass: false,
      error: String((error as Error)?.message ?? error).slice(0, 120),
    });
  }

  // 7. Ordered cleanup: supervisor, then executor. Every worker leaves with verified cleanup,
  // and residency holds no slot and charges no storage: every handoff here succeeds.
  const report = await s.close();
  const reaped = await deps.executor.close();
  const final = s.counters();
  const retired = events.filter((e) => e.kind === 'worker-retired');
  // The diagnostics of the whole run, after every worker retired. A summary of fixed codes and
  // counts. It does not change the pass of this case: its own `pass` reports the evidence.
  let summary: unknown;
  try {
    summary = diagnostics.finish({
      counters: final,
      records: s.records(),
      isolation: deps.executor.snapshot(),
      ...(deps.memoryLimitBytes === undefined ? {} : { memoryLimitBytes: deps.memoryLimitBytes }),
    }).summary;
  } catch {
    summary = { pass: false, declassified: false };
  }
  record({
    case: 'ordered cleanup',
    pass:
      report.unverifiedCleanups === 0 &&
      report.sessionsRetained === 0 &&
      report.heldSlots === 0 &&
      report.retainedStorageBytes === 0 &&
      final.residency.residentWorkers === 0 &&
      final.residency.storage.chargedBytes === 0 &&
      reaped === 'clean' &&
      deps.executor.snapshot().slotsInUse === 0 &&
      final.supervisor.residents === 0 &&
      final.supervisor.jobs === 0 &&
      final.transport.reservedBytes === 0 &&
      retired.every((e) => e.kind === 'worker-retired' && e.cleanup === 'verified'),
    reaped,
    workersRetired: retired.length,
    jobsEnded: final.supervisor.events.jobsEnded,
    reservedBytes: final.transport.reservedBytes,
    retainedStorageBytes: report.retainedStorageBytes,
    heldSlots: report.heldSlots,
    diagnostics: summary,
  });
  return rows;
}

const USAGE =
  'usage: node probe-resident.mjs <executor-config.json> <store-file> <results.json> --payload echo|synthetic';

/** Parses the command line strictly. Unknown, missing or repeated arguments are refused. */
export function parseProbeArgs(
  argv: readonly string[]
):
  | { ok: true; config: string; storeFile: string; results: string; payload: ProbePayload }
  | { ok: false; reason: string } {
  const [config, storeFile, results, flag, payload, ...rest] = argv;
  if (
    !config ||
    !storeFile ||
    !results ||
    [config, storeFile, results].some((a) => a.startsWith('--'))
  )
    return { ok: false, reason: USAGE };
  if (flag !== '--payload' || (payload !== 'echo' && payload !== 'synthetic') || rest.length > 0)
    return { ok: false, reason: USAGE };
  return { ok: true, config, storeFile, results, payload };
}

async function main(): Promise<number> {
  const parsed = parseProbeArgs(process.argv.slice(2));
  if (!parsed.ok) {
    console.error(parsed.reason);
    return 2;
  }
  const { readFileSync } = await import('node:fs');
  const input = JSON.parse(readFileSync(parsed.config, 'utf8')) as LinuxExecutorConfigInput;
  const config = validateExecutorConfig(input);
  if (!config.ok) {
    writeFileSync(
      parsed.results,
      `${JSON.stringify([{ case: 'config', pass: false, reason: config.reason }])}\n`,
      { mode: 0o600 }
    );
    return 1;
  }
  const bridge = createDiagnosticBridge({ maxWorkers: 2 });
  const executor = new LinuxExecutor(config.value, {
    onWorkerMeter: ({ op, ...record }) => {
      bridge.onWorkerRecord({ ...record, operation: op });
    },
    host: createNodeHostRunner(config.value),
    cgroupFs: createNodeCgroupFs(),
    files: createNodeStagingFiles(),
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: process.arch,
  });
  const rows: Row[] = [];
  const opened = await executor.open();
  rows.push({
    case: 'executor open',
    pass: opened.ok,
    ...(opened.ok ? {} : { reason: opened.reason }),
  });
  if (opened.ok) {
    const limits = resolveSupervisorLimits(PROBE_LIMITS);
    if (!limits.ok) throw new Error(limits.reason);
    const store = await FileRegionStore.create(
      parsed.storeFile,
      layoutFor(limits.value.residency),
      limits.value.residency.ioChunkBytes
    );
    try {
      rows.push(
        ...(await runResidentProbe({
          executor,
          store,
          payload: parsed.payload,
          bridge,
          memoryLimitBytes: config.value.profile.worker.memoryBytes,
        }))
      );
    } finally {
      await store.dispose();
    }
  } else {
    await executor.close();
  }
  const last = rows.at(-1);
  if (last?.case === 'ordered cleanup') {
    rows[rows.length - 1] = { ...last, meter: executor.workerMeterCounts() };
  }
  writeFileSync(parsed.results, `${JSON.stringify(rows, null, 1)}\n`, { mode: 0o600 });
  return rows.every((r) => r.pass) ? 0 : 1;
}

// Runs only as the entry file, so a test can import the probe without starting it.
if (/probe-resident\.(mjs|ts)$/.test(process.argv[1] ?? '')) {
  main().then(
    (code) => process.exit(code),
    (error: unknown) => {
      console.error(String((error as Error)?.message ?? error).slice(0, 200));
      process.exit(1);
    }
  );
}
