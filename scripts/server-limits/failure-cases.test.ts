// The evidence producers over the real supervisor, admission, residency and transport code and
// the in-process doubles of task 1.3 (server-workbook-calculation task 1.4). Every clock is manual,
// every outside reading is a fake, and the payload hooks only signal the fake executor. No
// process, socket, cgroup or real allocation is used. Results are synthetic: `liveEvidenceRow`
// must refuse each of them.
import { describe, expect, test } from 'bun:test';
import { resolveIsolationProfile } from '../../packages/server/src/isolation/limits';
import { type RegionStore, layoutFor } from '../../packages/server/src/residency/region-store';
import {
  FakeExecutor,
  type FakeWorker,
  MemoryStore,
  TINY,
} from '../../packages/server/src/supervisor/__tests__/fakes';
import type { ResidentExecutorPort } from '../../packages/server/src/supervisor/executor-port';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import {
  type CommandSink,
  WorkbookSupervisor,
} from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { createManualClock } from '../../packages/server/src/transport/clock';
import { createDiagnosticBridge, readBridgeSummary } from '../server-diagnostics/bridge';
import { producerRowGaps } from './case-check';
import { loweredPreflight } from './fixtures';
import {
  CPU_CASE_BUDGET_MICROS,
  HELD_REPLY_BYTES,
  type CaseRig,
  LIMITS_EXECUTOR_LOWERING,
  PRODUCED_CASES,
  PRODUCERS,
  produceCpu,
  type ProducedCaseId,
  caseLimits,
  caseStoreLayout,
  createLiveRig,
  liveEvidenceRow,
} from './failure-cases';
import type { GroupLimitsReading, OutsideProbe, PublishedSentinel } from './outside';
import { IGNORE_CAP_MS, REDUCED_WORKER_MEMORY_BYTES, createLimitsHandlers } from './payload';

const MIB = 1024 * 1024;

const REDUCED: GroupLimitsReading = Object.freeze({
  memoryMaxBytes: REDUCED_WORKER_MEMORY_BYTES,
  swapMaxBytes: 0,
  cpuQuotaMicros: 100_000,
  cpuPeriodMicros: 100_000,
  pidsMax: 64,
});

interface FakeOptions {
  /** The outside limits of every group. */
  readonly limits?: GroupLimitsReading;
  /** What the fake allocate step does to its worker. */
  readonly allocate?: 'memory-limit' | 'worker-lost';
  /** The sentinel changes between its two reads. */
  readonly sentinelChanges?: boolean;
  /** `false` leaves out the worker meter double: the trace then holds no worker record. */
  readonly meter?: boolean;
}

/**
 * The real supervisor over the fake executor, with tiny transport and storage. The payload
 * handlers are the real ones, one state per worker; only their resource hooks are fakes.
 */
function fakeRig(id: ProducedCaseId, options: FakeOptions = {}) {
  const clock = createManualClock(1_000);
  const exec = new FakeExecutor(clock, {});
  let oomKills = 0;
  let allocations = 0;
  const groupOf = new Map<FakeWorker, string>();
  const port: ResidentExecutorPort = {
    startResident(spec) {
      const ref: { worker: FakeWorker | null } = { worker: null };
      exec.handlers = createLimitsHandlers({
        allocate: () => {
          allocations++;
          // The fake kernel stops the worker a little later: a real limit takes time too.
          clock.schedule(200, () => {
            if (options.allocate !== 'worker-lost') oomKills++;
            ref.worker?.crash(options.allocate ?? 'memory-limit');
          });
          return new Promise<number>(() => undefined);
        },
        block: (capMs) => {
          // The spin branch burns past its budget. The ignore branch only blocks.
          if (capMs !== IGNORE_CAP_MS) {
            clock.schedule(100, () => ref.worker?.burn(CPU_CASE_BUDGET_MICROS + 5_000));
          }
          return new Promise<void>(() => undefined);
        },
      });
      const started = exec.startResident(spec);
      if (started.ok) {
        ref.worker = started.value as FakeWorker;
        groupOf.set(ref.worker, `/sys/fs/cgroup/fake/w${exec.workers.length}`);
      }
      return started;
    },
    forgetJob: (job) => exec.forgetJob(job),
    reap: () => exec.reap(),
  };
  const limits = caseLimits(id);
  const input = {
    ...limits,
    residency: {
      ...limits.residency,
      activeStorageBytes: 4096,
      idleStorageBytes: 1024,
      saveSlotBytes: 4096,
      totalStorageBytes: 16384,
      ioChunkBytes: 256,
    },
    transport: TINY.transport,
  };
  const resolved = resolveSupervisorLimits(input);
  if (!resolved.ok) throw new Error(resolved.reason);
  const store = new MemoryStore(layoutFor(resolved.value.residency));
  const events: SupervisorEvent[] = [];
  const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => clock.now() });
  /**
   * A synthetic worker meter, as `interruption.test.ts` uses: a start record for each begun
   * operation and an end record for each orderly end. A killed or lost operation gets no end
   * record, as a worker that died cannot write one. Test only: nothing here is a measurement.
   */
  let tMicros = 0;
  const meterDouble = (event: SupervisorEvent): void => {
    const kind =
      event.kind === 'operation-began'
        ? 1
        : event.kind === 'operation-ended'
          ? ({ completed: 3, refused: 4, cancelled: 5, failed: 6 } as Record<string, number>)[
              event.end
            ]
          : undefined;
    if (
      kind === undefined ||
      (event.kind !== 'operation-began' && event.kind !== 'operation-ended')
    )
      return;
    const attempt =
      event.kind === 'operation-began' ? event.attempt : (attempts.get(event.op) ?? 1);
    if (event.kind === 'operation-began') attempts.set(event.op, event.attempt);
    bridge.onWorkerRecord({
      worker: event.worker,
      operation: event.op,
      attempt,
      kind,
      tMicros: ++tMicros,
      value: 0,
    });
  };
  const attempts = new Map<number, number>();
  const created = WorkbookSupervisor.create({
    executor: port,
    store,
    clock,
    limits: input,
    onEvent: (event) => {
      events.push(event);
      bridge.onEvent(event);
      if (options.meter !== false) meterDouble(event);
    },
    onResidencyEvent: bridge.onResidencyEvent,
  });
  if (!created.ok) throw new Error(created.reason);
  const supervisor = created.value;
  const outside: OutsideProbe = {
    async workerGroups() {
      return exec.workers.filter((w) => w.state !== 'ended').map((w) => groupOf.get(w) ?? '');
    },
    async limits() {
      return options.limits ?? REDUCED;
    },
    async peaks() {
      return { memoryPeakBytes: 200 * MIB, swapPeakBytes: 0 };
    },
    async workGroup() {
      const cpu = exec.workers.reduce((n, w) => n + w.groupCpuMicros, 0);
      return { oomKills, cpuUsageMicros: cpu };
    },
  };
  let reads = 0;
  const sentinel: PublishedSentinel = {
    expectedSha256: 'a'.repeat(64),
    read: async () =>
      options.sentinelChanges === true && reads++ > 0 ? 'b'.repeat(64) : 'a'.repeat(64),
  };
  let finished: ReturnType<CaseRig['finish']> | null = null;
  const rig: CaseRig = {
    caseId: id,
    supervisor,
    events,
    outside,
    sentinel,
    now: () => clock.now(),
    supervisorNow: () => clock.now(),
    async pause(ms) {
      for (let left = ms; left > 0; left -= 50) {
        clock.advance(Math.min(50, left));
        await exec.flush();
      }
    },
    finish() {
      finished ??= (async () => {
        const closing = supervisor.close();
        for (let i = 0; i < 200; i++) {
          clock.advance(50);
          await exec.flush();
        }
        await closing;
        return bridge.finish({ counters: supervisor.counters(), records: supervisor.records() });
      })();
      return finished;
    },
  };
  return { rig, exec, allocations: () => allocations };
}

describe('profiles', () => {
  test('the executor lowering resolves and only lowers', () => {
    const r = resolveIsolationProfile(LIMITS_EXECUTOR_LOWERING);
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.value.worker.memoryBytes).toBe(256 * MIB);
  });

  for (const id of PRODUCED_CASES) {
    test(`${id}: the case limits resolve with the capsule transport, and the store has a layout`, () => {
      const layout = caseStoreLayout(id);
      expect(layout).not.toBeNull();
      expect(layout?.totalBytes).toBeLessThanOrEqual(4 * MIB);
    });
  }

  test('only the cpu case lowers the job CPU budget', () => {
    expect(caseLimits('cpu').admission?.jobCpuMicros).toBe(CPU_CASE_BUDGET_MICROS);
    expect(caseLimits('memory').admission).toBeUndefined();
  });

  test('a live rig refuses an unknown case and an executor that is not open', () => {
    const layout = caseStoreLayout('cpu');
    if (layout === null) throw new Error('layout');
    const outside = {} as OutsideProbe;
    const executor = { ready: false } as never;
    // The refusal comes before any store access.
    const store = { layout } as unknown as RegionStore;
    expect(createLiveRig({ caseId: 'queue' as never, executor, store, outside }).ok).toBe(false);
    const r = createLiveRig({ caseId: 'cpu', executor, store, outside });
    expect(r).toEqual({ ok: false, reason: 'executor-not-open' });
  });
});

describe('producers over fakes', () => {
  for (const id of PRODUCED_CASES) {
    test(`${id}: the canary passes its checks and stays synthetic`, async () => {
      const { rig } = fakeRig(id);
      const result = await PRODUCERS[id](rig);
      expect(result.steps.filter((s) => !s.pass).map((s) => s.name)).toEqual([]);
      expect(result.gaps).toEqual([]);
      // Check the emitted proof itself against the reader used by both merge paths.
      const { steps, observedLimits } = result;
      const row = { ...result.row, steps, observedLimits };
      expect(producerRowGaps(id, row, loweredPreflight())).toEqual([]);
      expect(
        producerRowGaps(id, { ...row, steps: steps.slice(0, -1) }, loweredPreflight())
      ).toContainEqual({ code: 'case-failed', case: id, field: 'steps.names' });
      expect(result.row.outcome).toBe('pass');
      expect(result.source).toBe('synthetic');
      expect(liveEvidenceRow(result)).toBeNull();
      expect(result.observedLimits.length).toBeGreaterThan(0);
      expect(result.observedLimits.every((l) => l.memoryMaxBytes === 256 * MIB)).toBe(true);
      expect(readBridgeSummary(result.row.diagnostics, 2)).toEqual(result.row.diagnostics);
      expect(result.row.diagnostics.supervisorEvents).toBeGreaterThan(0);
      expect(result.row.diagnostics.unsupported).not.toContain('worker-records-absent');
      // Every case but cancel-ack kills or loses the worker of its failed job.
      if (id === 'cancel-ack') expect(result.row.interruption).toBeNull();
      else expect(result.row.interruption?.workerInterrupted).toBe(1);
    }, 60_000);
  }

  test('cpu and second-session: the interruption binds the failed job and its proven exit', async () => {
    const cpu = await PRODUCERS.cpu(fakeRig('cpu').rig);
    expect(cpu.row.interruption).toMatchObject({
      jobs: 1,
      end: 'cpu-limit',
      provenExit: 'cpu-budget',
    });
    const second = await PRODUCERS['second-session'](fakeRig('second-session').rig);
    expect(second.row.interruption).toMatchObject({
      jobs: 1,
      end: 'memory-limit',
      provenExit: 'memory-limit',
    });
  }, 60_000);

  for (const id of ['cpu', 'second-session'] as const) {
    test(`${id} control: without an interrupted worker trace the case fails`, async () => {
      const result = await PRODUCERS[id](fakeRig(id, { meter: false }).rig);
      expect(result.row.interruption).toBeNull();
      expect(result.steps.filter((s) => !s.pass).map((s) => s.name)).toEqual([
        'interruption proven',
      ]);
      expect(result.row.outcome).toBe('fail');
    }, 60_000);
  }

  test('second-session: A fails from outside and in each supervisor view, B is served', async () => {
    const result = await PRODUCERS['second-session'](fakeRig('second-session').rig);
    expect(result.row.external).toMatchObject({ oomKillDelta: 1, groupGone: true });
    expect(result.row.external.otherEditElapsedMs as number).toBeLessThanOrEqual(1_000);
    expect(result.row.supervisor).toEqual({
      otherEditCause: 'completed',
      failure: 'memory-limit',
      attribution: 'memory-limit',
      endCause: 'memory-limit',
      reservationsReleased: true,
    });
  }, 60_000);

  test('second-session control: a loss without the outside event fails every cause', async () => {
    const result = await PRODUCERS['second-session'](
      fakeRig('second-session', { allocate: 'worker-lost' }).rig
    );
    expect(result.row.external.oomKillDelta).toBe(0);
    expect(result.row.supervisor.attribution).toBe('worker-lost');
    const failed = result.steps.filter((s) => !s.pass).map((s) => s.name);
    expect(failed).toContain('outside oom_kill rose');
    expect(failed).toContain('failure causes agree');
    expect(result.row.outcome).toBe('fail');
  }, 60_000);

  test('memory: the change is restored, recovered and verified, and nothing is replayed', async () => {
    const { rig } = fakeRig('memory');
    const result = await PRODUCERS.memory(rig);
    expect(result.row.supervisor).toMatchObject({
      attribution: 'memory-limit',
      endCause: 'memory-limit',
      acceptedEditsRecovered: true,
      failedCalculationReplayed: false,
      publishedFileUnchanged: true,
      nextJobCause: 'completed',
    });
    expect(result.row.external.oomKillDelta).toBe(1);
    const c = rig.supervisor.counters();
    expect(c.residency.activationsRestore).toBe(1);
    expect(c.residency.activationsRecover).toBe(1);
  }, 60_000);

  test('memory control: a loss without the outside event cannot claim a memory cause', async () => {
    const { rig } = fakeRig('memory', { allocate: 'worker-lost' });
    const result = await PRODUCERS.memory(rig);
    expect(result.row.outcome).toBe('fail');
    const codes = result.gaps.map((g) => `${g.code}:${g.field}`);
    expect(codes).toContain('cause-unproven:external.oomKillDelta');
    expect(codes).toContain('cause-unproven:supervisor.attribution');
  }, 60_000);

  test('memory control: a changed published sentinel fails the case', async () => {
    const { rig } = fakeRig('memory', { sentinelChanges: true });
    const result = await PRODUCERS.memory(rig);
    expect(result.row.supervisor.publishedFileUnchanged).toBe(false);
    expect(result.row.outcome).toBe('fail');
  }, 60_000);

  for (const id of ['memory', 'second-session', 'cpu'] as const) {
    test(`${id} control: limits above the reduced profile skip the adverse step`, async () => {
      const loose = { ...REDUCED, memoryMaxBytes: 1024 * MIB };
      const { rig, allocations } = fakeRig(id, { limits: loose });
      const result = await PRODUCERS[id](rig);
      expect(result.row.outcome).toBe('skipped');
      expect(allocations()).toBe(0);
      expect(rig.supervisor.counters().supervisor.operationEnds.killed).toBe(0);
    }, 60_000);
  }

  for (const key of ['cpuQuotaMicros', 'cpuPeriodMicros', 'pidsMax'] as const) {
    test(`an empty ${key} refuses the case before work`, async () => {
      const { rig, allocations } = fakeRig('memory', { limits: { ...REDUCED, [key]: 0 } });
      expect((await PRODUCERS.memory(rig)).row.outcome).toBe('skipped');
      expect(allocations()).toBe(0);
    });
  }

  test('a swap limit other than zero also skips', async () => {
    const { rig } = fakeRig('cancel-timeout', { limits: { ...REDUCED, swapMaxBytes: MIB } });
    expect((await PRODUCERS['cancel-timeout'](rig)).row.outcome).toBe('skipped');
  }, 60_000);

  test('cancel-timeout: the group is gone after the window and within the slack', async () => {
    const { rig } = fakeRig('cancel-timeout');
    const result = await PRODUCERS['cancel-timeout'](rig);
    const after = result.row.external.terminateAfterMs as number;
    expect(after).toBeGreaterThanOrEqual(250);
    expect(after).toBeLessThanOrEqual(500);
    expect(result.row.supervisor.kill).toBe('cancel-timeout');
  }, 60_000);

  test('cpu: the outside CPU reaches the lowered budget and the reader stayed blocked', async () => {
    const { rig } = fakeRig('cpu');
    const result = await PRODUCERS.cpu(rig);
    expect(result.row.supervisor.cpuBudgetMicros).toBe(CPU_CASE_BUDGET_MICROS);
    expect(result.row.external.cpuUsageMicros as number).toBeGreaterThanOrEqual(
      CPU_CASE_BUDGET_MICROS
    );
    expect(result.row.supervisor.readerBlocked).toBe(true);
  }, 60_000);

  test('cpu: a nonempty reply stays unread through the kill, bounded, and drains after it', async () => {
    const { rig } = fakeRig('cpu');
    const result = await produceCpu(rig);
    expect(result.row.supervisor.bufferedReplyBytes).toBe(HELD_REPLY_BYTES);
    expect(result.row.supervisor).toMatchObject({ kill: 'cpu-budget', endCause: 'cpu-limit' });
    const steps = Object.fromEntries(result.steps.map((s) => [s.name, s.pass]));
    expect(steps).toMatchObject({
      'held edit completed': true,
      'unread reply bounded': true,
      'unread reply released after termination': true,
    });
    // The held reply is a replay in memory: no transport reservation outlives the worker.
    expect(rig.supervisor.counters().transport.reservedBytes).toBe(0);
  }, 60_000);

  test('cpu: the second open recovers and one recovered edit echoes its exact body once', async () => {
    const result = await produceCpu(fakeRig('cpu').rig);
    expect(result.steps.find((s) => s.name === 'recover')).toEqual({ name: 'recover', pass: true });
    expect(result.row.supervisor.nextJobCause).toBe('completed');
    expect(result.row.diagnostics.workerElapsedMeasured).toBe(2);
    expect(result.row.outcome).toBe('pass');
  }, 60_000);

  // Each fault changes only the second open or the reply of the recovered edit. `none` wraps
  // both and changes nothing: it shows that the wrapper alone keeps the case passing.
  type RecoveryFault =
    'none' | 'new' | 'restore' | 'resident' | 'drop-reply' | 'two-replies' | 'changed-echo';
  for (const fault of [
    'none',
    'new',
    'restore',
    'resident',
    'drop-reply',
    'two-replies',
    'changed-echo',
  ] as const satisfies readonly RecoveryFault[]) {
    test(`cpu control, recovery fault ${fault}: the recover step checks it`, async () => {
      const { rig } = fakeRig('cpu');
      const s = rig.supervisor;
      const open = s.open.bind(s);
      const submit = s.submit.bind(s);
      let opens = 0;
      s.open = async (key) => {
        const r = await open(key);
        opens++;
        if (opens !== 2 || !r.ok || !['new', 'restore', 'resident'].includes(fault)) return r;
        return { ok: true, value: { ...r.value, mode: fault as typeof r.value.mode } };
      };
      s.submit = (op) => {
        const reply = op.sink.reply;
        if (opens !== 2 || op.kind !== 'echo' || reply === undefined) return submit(op);
        const sink = { ...op.sink };
        sink.reply = (message) => {
          if (fault === 'drop-reply') return message.body.discard();
          if (fault === 'two-replies') reply.call(op.sink, message);
          if (fault !== 'changed-echo') return reply.call(op.sink, message);
          const body = message.body;
          return reply.call(op.sink, {
            ...message,
            body: {
              channel: body.channel,
              metadata: body.metadata,
              declaredMaxBytes: body.declaredMaxBytes,
              discard: () => body.discard(),
              next: async () => {
                const read = await body.next();
                if (read.kind !== 'page') return read;
                const bytes = read.page.bytes.slice();
                bytes[0] = (bytes[0] ?? 0) ^ 1;
                const page = { bytes, length: bytes.length, release: () => read.page.release() };
                return { kind: 'page', page };
              },
            },
          });
        };
        return submit({ ...op, sink });
      };
      const result = await produceCpu(rig);
      expect(opens).toBe(2);
      const pass = fault === 'none';
      expect(result.steps.find((x) => x.name === 'recover')).toEqual({ name: 'recover', pass });
      expect(result.row.outcome).toBe(pass ? 'pass' : 'fail');
    }, 60_000);
  }

  for (const reader of ['drain', 'absent'] as const) {
    test(`cpu control, reader ${reader}: the blocked-reader check fails`, async () => {
      const result = await produceCpu(fakeRig('cpu').rig, reader);
      expect(result.row.supervisor.readerBlocked).toBe(false);
      expect(result.gaps).toContainEqual({
        code: 'case-failed',
        case: 'cpu',
        field: 'supervisor.readerBlocked',
      });
      expect(result.row.outcome).toBe('fail');
      // The kill itself still happened: only the reader property fails.
      expect(result.row.supervisor).toMatchObject({ kill: 'cpu-budget', endCause: 'cpu-limit' });
    }, 60_000);
  }
});

/**
 * Faults of one echo reply between the real supervisor and the producer's sink: the reply is
 * withheld, its bytes change, it comes twice, the end comes twice, or the reply comes after the
 * end. Each edit of each case must catch each fault; the unchanged run must pass.
 */
type EchoFault = 'none' | 'drop' | 'corrupt' | 'double' | 'end-twice' | 'reply-after-end';

function faultEcho(rig: CaseRig, target: number, fault: EchoFault): () => number {
  let edits = 0;
  const s = rig.supervisor as WorkbookSupervisor;
  const submit = s.submit.bind(s);
  s.submit = (command) => {
    if (command.kind !== 'echo' || ++edits !== target || fault === 'none') return submit(command);
    const { reply, ended } = command.sink;
    let late: Parameters<NonNullable<CommandSink['reply']>>[0] | null = null;
    const sink: CommandSink = {
      reply: (msg) => {
        if (fault === 'drop') return msg.body.discard();
        if (fault === 'reply-after-end') return void (late = msg);
        if (fault === 'corrupt') {
          const next = msg.body.next.bind(msg.body);
          const body = Object.create(msg.body) as typeof msg.body;
          body.next = async () => {
            const read = await next();
            if (read.kind === 'page') read.page.bytes[0] = (read.page.bytes[0] ?? 0) ^ 1;
            return read;
          };
          return reply?.({ ...msg, body });
        }
        if (fault === 'double') void reply?.(msg);
        return reply?.(msg);
      },
      ended: (end) => {
        ended(end);
        if (fault === 'end-twice') ended(end);
        if (late !== null) void reply?.(late);
      },
    };
    return submit({ ...command, sink });
  };
  return () => edits;
}

describe('every edit checks its exact echo', () => {
  const EDITS = [
    ['memory', 1],
    ['cancel-ack', 1],
    ['second-session', 2],
    ['cpu', 2],
  ] as const;
  for (const [id, count] of EDITS) {
    test(`${id}: the unchanged echoes pass`, async () => {
      const { rig } = fakeRig(id);
      const edits = faultEcho(rig, 1, 'none');
      const result = await PRODUCERS[id](rig);
      expect(edits()).toBe(count);
      expect(result.steps.find((s) => s.name === 'edits echoed exactly')?.pass).toBe(true);
      expect(result.row.outcome).toBe('pass');
    }, 60_000);
    for (const fault of ['drop', 'corrupt', 'double', 'end-twice', 'reply-after-end'] as const) {
      for (let target = 1; target <= count; target++) {
        test(`${id} control: edit ${target} with fault ${fault} fails the case`, async () => {
          const { rig } = fakeRig(id);
          const edits = faultEcho(rig, target, fault);
          const result = await PRODUCERS[id](rig);
          expect(edits()).toBe(count);
          const failed = result.steps.filter((s) => !s.pass).map((s) => s.name);
          expect(failed).toContain('edits echoed exactly');
          expect(result.row.outcome).toBe('fail');
        }, 60_000);
      }
    }
  }
});
