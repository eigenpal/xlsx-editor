// The live producer on the isolation owner's trusted in-memory host (server-workbook-calculation
// task 1.4). It runs the real executor, the real worker gate, the production supervisor and the
// synthetic capsule payload in one process, with tiny storage. Nothing starts a process or reads
// host state. This is deterministic unit proof of the producer only: it never counts as live
// evidence. Each control breaks one property and expects the check of its case to fail.
import { describe, expect, spyOn, test } from 'bun:test';
import {
  FAST,
  FakeWorld,
  SUP,
  makeExecutor,
  testConfig,
} from '../../packages/server/src/isolation/__tests__/fake-host';
import { CgroupReader } from '../../packages/server/src/isolation/cgroup';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import type { PayloadModule } from '../../packages/server/src/isolation/gate';
import { layoutFor } from '../../packages/server/src/residency/region-store';
import { MemoryStore } from '../../packages/server/src/supervisor/__tests__/fakes';
import { capsuleRun } from '../../packages/server/src/supervisor/capsule-payload';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { CommandSink } from '../../packages/server/src/supervisor/supervisor-types';
import type { IncomingBody } from '../../packages/server/src/transport/incoming';
import { run as syntheticRun } from '../server-isolation/payload-synthetic';
import { CLEANUP_MIN_CYCLES, type CaseId, PRODUCER_CASES, checkCase } from './cases';
import { preflightGaps } from './case-check';
import { rec } from './json';
import { buildPart, partGaps, partPassed, resultRows } from './part';
import {
  PRODUCER_LIMITS,
  type ProducedCase,
  type ProducerDeps,
  type ProducerResult,
  runLimitsProducer,
} from './producer';
import { PROFILE_ID, profileSha256 } from './profile';

/** The in-memory store holds at most 64 KiB, so the tests scale the storage layout down. */
const TEST_RESIDENCY = {
  activeStorageBytes: 16 * 1024,
  idleStorageBytes: 4 * 1024,
  saveSlotBytes: 16 * 1024,
  totalStorageBytes: 64 * 1024,
  ioChunkBytes: 1024,
};

interface Rig {
  world: FakeWorld;
  deps: ProducerDeps;
}

function rig(over: Partial<ProducerDeps> = {}, payload: PayloadModule['run'] = syntheticRun): Rig {
  const world = new FakeWorld();
  world.faults.payload = { run: payload } as PayloadModule;
  const config = testConfig(FAST);
  const staging = world.staging();
  const limits = resolveSupervisorLimits({ ...PRODUCER_LIMITS, residency: TEST_RESIDENCY });
  if (!limits.ok) throw new Error(limits.reason);
  const deps: ProducerDeps = {
    config,
    residency: TEST_RESIDENCY,
    cycles: 3,
    openCase: async () => {
      const executor = makeExecutor(world, config, staging);
      const opened = await executor.open();
      if (!opened.ok) return { ok: false, reason: opened.reason };
      return {
        ok: true,
        value: {
          executor,
          controllers: opened.value.controllers,
          reaped: opened.value.reaped,
          store: new MemoryStore(layoutFor(limits.value.residency)),
          disposeStore: async () => true,
          attachMeter: () => undefined,
        },
      };
    },
    openUnproven: async (namespace) => {
      const c = validateExecutorConfig({ ...config, namespace });
      if (!c.ok) return { refusal: `config-${c.reason}`, ready: false, launchRequests: 0 };
      const executor = makeExecutor(world, c.value, staging);
      const opened = await executor.open();
      return {
        refusal: opened.ok ? null : opened.reason,
        ready: executor.ready,
        launchRequests: executor.snapshot().launchRequests,
      };
    },
    cgroup: new CgroupReader(world.cgroupFs()),
    readPinned: (path, max) => staging.readPinned(path, max),
    openHandles: async () => 10,
    supervisorGroup: async () => SUP,
    commit: 'a'.repeat(40),
    nodeVersion: 'v24.1.0',
    ...over,
  };
  return { world, deps };
}

const byId = (r: ProducerResult, id: CaseId): ProducedCase => {
  const c = r.cases.find((x) => x.id === id);
  if (c === undefined) throw new Error(id);
  return c;
};

const gapsOf = (c: ProducedCase) => checkCase(c.id, c);

/** The operator header of a test study: the readings of this rig as its pins. */
function header(r: ProducerResult) {
  return { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...r.pins } };
}

describe('producer on the in-memory host', () => {
  test('the queue measures original bytes and all callbacks through shutdown', async () => {
    const submit = WorkbookSupervisor.prototype.submit;
    let earlier: CommandSink | undefined;
    let refused: CommandSink | undefined;
    let changed = 0;
    const spy = spyOn(WorkbookSupervisor.prototype, 'submit').mockImplementation(function (
      this: WorkbookSupervisor,
      op
    ) {
      if (op.kind !== 'echo' || op.body instanceof Uint8Array) return submit.call(this, op);
      if (op.request === 1 && op.body && Symbol.iterator in op.body.chunks) {
        const chunks = op.body.chunks;
        const changedInput = function* () {
          for (const bytes of chunks) {
            bytes[0] ^= 1;
            changed++;
            yield bytes;
          }
        };
        return submit.call(this, { ...op, body: { ...op.body, chunks: changedInput() } });
      }
      if (op.request === 2) earlier = op.sink;
      if (op.request === 9) refused = op.sink;
      if (op.request !== 100) return submit.call(this, op);
      return submit.call(this, {
        ...op,
        sink: {
          ...op.sink,
          reply(message) {
            // Both stale recipients must see the extra callback. Only the valid one consumes the body.
            const extra = {
              ...message,
              body: {
                ...message.body,
                next: async () => ({ kind: 'end' as const }),
                discard: () => {},
              },
            };
            void earlier?.reply?.(extra);
            void refused?.reply?.(extra);
            return op.sink.reply?.(message);
          },
        },
      });
    });
    try {
      const item = byId(await runLimitsProducer(rig({ cycles: 1 }).deps), 'queue');
      expect(changed).toBe(1);
      expect(item.external.echoesIntact).toBe(6);
      expect(item.supervisor.refusedSinkCalls).toBe(1);
      expect(gapsOf(item).map((gap) => gap.field)).toEqual([
        'external.echoesIntact',
        'supervisor.refusedSinkCalls',
      ]);
    } finally {
      spy.mockRestore();
    }
  });

  test.each(['late', 'refused'] as const)(
    'cleanup excludes an edit with a %s delivery',
    async (fault) => {
      const submit = WorkbookSupervisor.prototype.submit;
      let earlier: CommandSink | undefined;
      const spy = spyOn(WorkbookSupervisor.prototype, 'submit').mockImplementation(function (
        this: WorkbookSupervisor,
        op
      ) {
        if (op.kind === 'echo' && op.body instanceof Uint8Array && op.body.length === 16) {
          if (op.request === 3) {
            earlier = op.sink;
            const result = submit.call(this, op);
            if (fault === 'refused')
              return {
                ok: false,
                reason: 'admission',
                admission: 'edit-batches',
                residency: 'none',
              };
            return result;
          }
          if (op.request === 6 && fault === 'late') {
            earlier?.ended({ cause: 'completed', invalidationsRetained: false, shutdown: false });
          }
        }
        return submit.call(this, op);
      });
      try {
        const item = byId(await runLimitsProducer(rig({ cycles: 2 }).deps), 'cleanup');
        expect(earlier).toBeDefined();
        expect(item.external.cycles).toBe(1);
      } finally {
        spy.mockRestore();
      }
    }
  );

  // The initial batch, the held upload and the first edit after the queue clears.
  for (const request of [1, 100, 103]) {
    test.each(['missing', 'duplicate', 'changed', 'aborted', 'two ends', 'late'] as const)(
      'queue request ' + request + ' detects %s delivery on a completed job',
      async (fault) => {
        const submit = WorkbookSupervisor.prototype.submit;
        let touched = 0;
        const spy = spyOn(WorkbookSupervisor.prototype, 'submit').mockImplementation(function (
          this: WorkbookSupervisor,
          op
        ) {
          if (op.kind !== 'echo' || op.request !== request) return submit.call(this, op);
          return submit.call(this, {
            ...op,
            sink: {
              ...op.sink,
              ended(end) {
                if (fault === 'two ends') op.sink.ended(end);
                if (fault !== 'late') op.sink.ended(end);
              },
              async reply(message) {
                touched++;
                if (fault === 'missing') return message.body.discard();
                if (fault === 'late') {
                  op.sink.ended({
                    cause: 'completed',
                    invalidationsRetained: false,
                    shutdown: false,
                  });
                }
                const reply = op.sink.reply!;
                const body: IncomingBody = {
                  ...message.body,
                  discard: () => message.body.discard(),
                  async next() {
                    const read = await message.body.next();
                    if (fault === 'changed' && read.kind === 'page') read.page.bytes[0] ^= 1;
                    if (fault === 'aborted' && read.kind === 'end') {
                      return { kind: 'aborted', reason: 'cancelled' };
                    }
                    return read;
                  },
                };
                if (fault === 'duplicate') void reply({ ...message, body });
                return reply({ ...message, body });
              },
            },
          });
        });
        try {
          const item = byId(await runLimitsProducer(rig({ cycles: 1 }).deps), 'queue');
          expect(touched).toBe(1);
          expect(item.supervisor.nextEditCause).toBe('completed');
          const field =
            request === 1 ? 'echoesIntact' : request === 100 ? 'heldEditIntact' : 'nextEditIntact';
          expect(gapsOf(item).map((gap) => gap.field)).toContain('external.' + field);
        } finally {
          spy.mockRestore();
        }
      }
    );
  }

  test('each case meets its checks, and only the cycle count is short', async () => {
    const r = await runLimitsProducer(rig().deps);
    expect(r.cases.map((c): string => c.id).sort()).toEqual([...PRODUCER_CASES].sort());
    for (const id of ['queue', 'capacity', 'refusal'] as const) {
      expect(gapsOf(byId(r, id))).toEqual([]);
    }
    // Three cycles here; the check requires 100.
    expect(gapsOf(byId(r, 'cleanup'))).toEqual([
      { code: 'field-invalid', case: 'cleanup', field: 'external.cycles' },
    ]);
    expect(r.reaps).toEqual(['clean', 'clean', 'clean']);
    expect(preflightGaps(rec(r.preflight))).toEqual([]);
  });

  test('the in-memory host gives no worker records, and the summary says so', async () => {
    const r = await runLimitsProducer(rig().deps);
    for (const id of ['queue', 'capacity', 'cleanup'] as const) {
      const d = byId(r, id).diagnostics;
      expect(d).toMatchObject({ declassified: true, lostEvents: 0, overflow: 0, findings: [] });
      expect(d?.unsupported).toEqual(['worker-records-absent']);
    }
    expect(byId(r, 'refusal').diagnostics).toBeNull();
    // So the part never passes here: no live success from a test host.
    const part = buildPart(r, header(r));
    expect(partPassed(part)).toBe(false);
    expect(resultRows(part, ['queue', 'cleanup'])).toEqual([
      { case: 'queue', pass: false },
      { case: 'cleanup', pass: false },
    ]);
  });

  test(
    'the full cleanup count runs within the recorder caps',
    async () => {
      const r = await runLimitsProducer(rig({ cycles: CLEANUP_MIN_CYCLES }).deps);
      const c = byId(r, 'cleanup');
      expect(gapsOf(c)).toEqual([]);
      expect(c.external.cycles).toBe(CLEANUP_MIN_CYCLES);
      expect(c.diagnostics).toMatchObject({ overflow: 0, lostEvents: 0 });
    },
    { timeout: 60_000 }
  );

  test('pins are read from the pinned files, not copied', async () => {
    const r = await runLimitsProducer(rig().deps);
    const config = testConfig(FAST);
    expect(r.pins).toMatchObject({
      seccompSha256: config.seccompProfile.sha256,
      gateBundleSha256: config.gateBundle.sha256,
      payloadBundleSha256: config.payloadBundle.sha256,
      imageId: config.imageId,
    });
    const part = buildPart(r, header(r));
    expect(part.pinCheck).toEqual({
      commit: 'match',
      seccompSha256: 'match',
      gateBundleSha256: 'match',
      payloadBundleSha256: 'match',
      imageId: 'match',
      node: 'match',
    });
  });
});

describe('controls', () => {
  test('a payload without the stall revision and checkpoints fails capacity and cleanup', async () => {
    const r = await runLimitsProducer(rig({}, capsuleRun({ compute: () => 0 })).deps);
    expect(gapsOf(byId(r, 'capacity')).length).toBeGreaterThan(0);
    expect(gapsOf(byId(r, 'cleanup'))).toContainEqual({
      code: 'field-invalid',
      case: 'cleanup',
      field: 'external.cycles',
    });
    // The queue case holds the worker with a client upload, not with the payload.
    expect(gapsOf(byId(r, 'queue'))).toEqual([]);
  });

  test('an executor that opens for the control namespace fails the refusal case', async () => {
    const r = await runLimitsProducer(
      rig({
        openUnproven: async () => ({ refusal: null, ready: true, launchRequests: 1 }),
      }).deps
    );
    expect(gapsOf(byId(r, 'refusal')).map((g) => g.field)).toEqual(
      expect.arrayContaining(['external.executorRefusal', 'supervisor.launchRequests'])
    );
  });

  test('a worker group that stays after its exit fails the cleanup case', async () => {
    const { world, deps } = rig();
    world.faults.sliceStays = true;
    const r = await runLimitsProducer(deps);
    expect(gapsOf(byId(r, 'cleanup')).map((g) => g.field)).toContain('external.leftoverGroups');
  });

  for (const [before, after] of [
    ['  ', '5000000'],
    ['5000000', ''],
    ['-100', '0x10'],
  ] as const) {
    test(`cleanup requires decimal memory readings (${JSON.stringify([before, after])})`, async () => {
      const { deps } = rig({ cycles: 1 });
      let reads = 0;
      const original = deps.cgroup.text.bind(deps.cgroup);
      deps.cgroup.text = async (path: string) =>
        path === SUP + '/memory.current' ? (++reads === 1 ? before : after) : original(path);
      const cleanup = byId(await runLimitsProducer(deps), 'cleanup');
      expect(reads).toBe(2);
      expect(cleanup.external).not.toHaveProperty('supervisorMemoryDeltaBytes');
      expect(gapsOf(cleanup).map((g) => g.field)).toContain('external.supervisorMemoryDeltaBytes');
    });
  }

  test('growth of handles or supervisor memory fails the cleanup case', async () => {
    let handles = 10;
    const r = await runLimitsProducer(rig({ openHandles: async () => handles++ }).deps);
    expect(gapsOf(byId(r, 'cleanup')).map((g) => g.field)).toContain('external.leftoverHandles');
    const s = await runLimitsProducer(rig({ supervisorGroup: async () => null }).deps);
    expect(gapsOf(byId(s, 'cleanup'))).toContainEqual({
      code: 'field-missing',
      case: 'cleanup',
      field: 'external.supervisorMemoryDeltaBytes',
    });
  });

  test('a changed pinned file is a pin mismatch', async () => {
    const { deps } = rig();
    const r = await runLimitsProducer({
      ...deps,
      readPinned: async (path, max) => {
        const bytes = await deps.readPinned(path, max);
        return path.endsWith('gate.mjs') && bytes !== null ? new Uint8Array([...bytes, 1]) : bytes;
      },
    });
    const operator = { ...r.pins, gateBundleSha256: testConfig(FAST).gateBundle.sha256 };
    const part = buildPart(r, { profile: header(r).profile, pins: operator });
    expect(partGaps(part)).toContainEqual({
      code: 'pins-mismatch',
      field: 'pinCheck.gateBundleSha256',
    });
  });

  test('a store that cannot open fails every case that needs it, never passes', async () => {
    const r = await runLimitsProducer(
      rig({ openCase: async () => ({ ok: false, reason: 'envelope-mismatch' }) }).deps
    );
    for (const id of ['queue', 'capacity', 'cleanup'] as const) {
      expect(byId(r, id).outcome).toBe('fail');
      expect(gapsOf(byId(r, id)).length).toBeGreaterThan(0);
    }
    expect(r.preflight).toBeNull();
    expect(r.reaps).toEqual([]);
  });
});
