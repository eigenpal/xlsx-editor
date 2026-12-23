/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The confirm of a durable write (server task 2.3): a real journal over a small residency double,
// the production writer handlers in the fake executor's in-process capsule, and the real runner
// and transport. The write that the confirm answers is prepared through the worker's own handler.
// Small synthetic workbooks from the fixture builder only. Each fault has a control.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createJournalStorage, type JournalStorage, storageLimits } from '../../journal/storage';
import { MemoryRegionStore, tinyProfile } from '../../residency/__tests__/doubles';
import { layoutFor } from '../../residency/region-store';
import { StorageLedger } from '../../residency/storage-ledger';
import { InFlightBudget } from '../../transport/budget';
import { createManualClock } from '../../transport/clock';
import {
  type WriterHandlers,
  generationText,
  writerHandlers,
} from '../../workbook-writer/handlers';
import {
  WRITE_REPLY_MAX_BYTES,
  type WireReceipt,
  decodeConfirmReply,
  decodeWriteReply,
  encodeConfirmReply,
} from '../../workbook-wire/write';
import type { CapsuleHandlers } from '../capsule';
import { type SupervisorLimitsInput, resolveSupervisorLimits } from '../limits';
import type { MaintenanceDeps } from '../maintenance';
import type { OperationRequest } from '../runner';
import { replayBody } from '../replay-body';
import { openWorkerLink } from '../wiring';
import { confirmJournalWrite } from '../writer-confirm';
import { openJournalWorkbook } from '../writer-open';
import { FakeExecutor, TINY, type WorkerScript } from './fakes';

const CHUNK = 1024;
const JOB_BYTES = 64 * 1024;
const GEN = Uint8Array.from({ length: 16 }, (_, i) => (i * 29 + 3) & 255);
const GEN_TEXT = generationText(GEN) as string;
const enc = new TextEncoder();

function limitsInput(): SupervisorLimitsInput {
  const t = TINY.transport ?? {};
  return {
    ...TINY,
    transport: {
      ...t,
      maxPageBytes: 256,
      channels: {
        ...(t.channels as object),
        job: { pageBytes: 256, windowPages: 2, maxBodyBytes: JOB_BYTES },
      },
    } as SupervisorLimitsInput['transport'],
  };
}
const LIMITS = (() => {
  const r = resolveSupervisorLimits(limitsInput());
  if (!r.ok) throw new Error(r.reason);
  return r.value;
})();

/** The journal of a new session over one small synthetic workbook. */
async function journal(): Promise<JournalStorage> {
  const profile = tinyProfile({
    activeStorageBytes: 16384,
    idleStorageBytes: 4096,
    ioChunkBytes: CHUNK,
    totalStorageBytes: 53248,
  });
  const ledger = new StorageLedger(new MemoryRegionStore(layoutFor(profile)), CHUNK);
  const reservation = ledger.reserve('active', 1);
  const access = reservation === null ? null : ledger.access(reservation);
  const limits = storageLimits(CHUNK, 16384, { receiptLimit: 8 });
  if (access === null || limits === null) throw new Error('storage');
  const bytes = buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] });
  const made = await createJournalStorage(ledger, access, limits, {
    generation: GEN,
    writerToken: 1,
    upload: {
      declaredBytes: bytes.length,
      bytes: (async function* () {
        yield bytes;
      })(),
    },
  });
  if (!made.ok) throw new Error(made.reason);
  return made.storage;
}

/** Replaces the worker's confirm, for reply faults. Gets the worker handle and the real one. */
type ConfirmWrap = (
  real: WriterHandlers['confirm'],
  worker: () => FakeExecutor['workers'][number]
) => WriterHandlers['confirm'];

/** One worker with the production writer handlers, opened from a new journal. */
async function session(options: { script?: WorkerScript; wrap?: ConfirmWrap } = {}) {
  const clock = createManualClock(1_000);
  const made: WriterHandlers[] = [];
  const handlers = (): CapsuleHandlers => {
    const w = writerHandlers({
      maxInputBytes: JOB_BYTES,
      maxPageBytes: 4096,
      maxChunkBytes: CHUNK,
    });
    made.push(w);
    const confirm = options.wrap?.(w.confirm, () => exec.workers[0]!) ?? w.confirm;
    return { open: w.open, view: w.view, write: w.write, confirm };
  };
  // The handlers run only at the start below, after `exec` exists.
  const exec = new FakeExecutor(clock, handlers, limitsInput());
  if (options.script !== undefined) exec.scripts.push(options.script);
  if (!exec.startResident({ mode: 0 }).ok) throw new Error('start');
  const handle = exec.workers[0]!;
  const pump = async <T>(promise: Promise<T>): Promise<T> => {
    let done = false;
    void promise.finally(() => {
      done = true;
    });
    for (let i = 0; i < 400 && !done; i++) {
      await exec.flush();
      if (!done) clock.advance(1);
    }
    return promise;
  };
  await pump(handle.ready);
  let op = 1;
  const link = openWorkerLink(handle, {
    limits: exec.limits,
    budget: new InFlightBudget(),
    clock,
    nextOp: () => op++,
    onLost: () => undefined,
    onBegan: () => undefined,
  });
  if (link === null) throw new Error('link');
  const ends: string[] = [];
  const deps: MaintenanceDeps = {
    runner: link.runner,
    limits: exec.limits,
    ioChunkBytes: CHUNK,
    ended: (command, result) => {
      ends.push(`${command}:${result.end}`);
      if (result.op > 0) exec.forgetJob(result.op);
    },
  };
  const storage = await journal();
  const opened = await pump(openJournalWorkbook(deps, storage));
  if (opened === null || typeof opened !== 'object') throw new Error('open');
  const worker = made[0]!;
  let requestId = 0;
  /** Prepares a write of A1 in the worker and journals its record: the receipt and sequence. */
  const prepare = async (value: number) => {
    const revision = storage.journal.state.revision;
    const raw = enc.encode(
      JSON.stringify({
        protocol: 1,
        generation: GEN_TEXT,
        requestId: ++requestId,
        baseRevision: revision,
        kind: 'edit',
        ops: [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value } }],
      })
    );
    const answer = await worker.write({
      revision,
      body: replayBody('edit', new Uint8Array(28), [raw]),
      signal: new AbortController().signal,
      limitBytes: WRITE_REPLY_MAX_BYTES,
    });
    if (!answer.ok) throw new Error(answer.reason);
    const reply = decodeWriteReply(answer.bytes);
    if (reply.kind !== 'prepared') throw new Error(reply.kind);
    const committed = await storage.journal.commit({
      requestId: reply.receipt.requestId,
      contentDigest: Uint8Array.from(Buffer.from(reply.receipt.contentDigest, 'hex')),
      revision: reply.receipt.revision,
      writerToken: 1,
      payload: reply.record,
    });
    if (committed.kind !== 'durable') throw new Error(committed.kind);
    return { receipt: reply.receipt, sequence: committed.sequence };
  };
  const confirm = (receipt: WireReceipt, sequence: number) =>
    pump(confirmJournalWrite(deps, receipt, sequence));
  return { handle, ends, worker, prepare, confirm };
}

/** A confirm that answers with the real reply changed by `change`. */
const rewrite =
  (change: (bytes: Uint8Array) => Uint8Array): ConfirmWrap =>
  (real) =>
  async (ctx) => {
    const r = await real(ctx);
    return r.ok ? { ok: true, bytes: change(r.bytes) } : r;
  };
const reencode = (edit: (reply: Record<string, unknown>) => Record<string, unknown>) =>
  rewrite((bytes) => {
    const reply = decodeConfirmReply(bytes);
    if (reply.kind !== 'confirmed') return bytes;
    return encodeConfirmReply(edit({ ...reply }) as never) as Uint8Array;
  });

describe('confirmJournalWrite', () => {
  test('a matching confirm returns the committed summary, also for the next write', async () => {
    const s = await session();
    const first = await s.prepare(5);
    const out = await s.confirm(first.receipt, first.sequence);
    expect(out).toMatchObject({
      kind: 'confirmed',
      requestId: first.receipt.requestId,
      sequence: first.sequence,
      summary: { revision: 2, evaluations: 0 },
    });
    const second = await s.prepare(6);
    expect(await s.confirm(second.receipt, second.sequence)).toMatchObject({
      sequence: second.sequence,
      summary: { revision: 3 },
    });
    expect(s.ends).toEqual(['open:completed', 'confirm:completed', 'confirm:completed']);
    expect(s.worker.counters()).toMatchObject({ confirms: 2, confirmRefusals: 0 });
  });

  test('a confirm that the worker refuses is null', async () => {
    // `q0` is the sequence of a write that the worker confirmed before the held one.
    const cases = {
      'old sequence': (r: WireReceipt, _q: number, q0: number) => [r, q0] as const,
      'other request id': (r: WireReceipt, q: number) =>
        [{ ...r, requestId: r.requestId + 1 }, q] as const,
      'other revision': (r: WireReceipt, q: number) =>
        [{ ...r, baseRevision: r.baseRevision + 1, revision: r.revision + 1 }, q] as const,
      'confirmed twice': (r: WireReceipt, q: number) => [r, q] as const,
    };
    for (const [name, change] of Object.entries(cases)) {
      const s = await session();
      const before = await s.prepare(4);
      if ((await s.confirm(before.receipt, before.sequence)) === null) throw new Error(name);
      const held = await s.prepare(5);
      if (name === 'confirmed twice') await s.confirm(held.receipt, held.sequence);
      const [receipt, sequence] = change(held.receipt, held.sequence, before.sequence);
      expect([name, await s.confirm(receipt, sequence)]).toEqual([name, null]);
      // The worker answered with a refusal: the operation completed, the reply refused.
      expect([name, s.ends.at(-1)]).toEqual([name, 'confirm:completed']);
      expect([name, s.worker.counters().confirmRefusals]).toEqual([name, 1]);
    }
  });

  test('an invalid receipt or sequence starts no operation', async () => {
    const s = await session();
    const held = await s.prepare(5);
    const begins = s.handle.begins.length;
    for (const [receipt, sequence] of [
      [held.receipt, 0],
      [held.receipt, 1.5],
      [held.receipt, Number.MAX_SAFE_INTEGER + 1],
      [{ ...held.receipt, revision: held.receipt.revision + 1 }, held.sequence],
      [{ ...held.receipt, contentDigest: 'x' }, held.sequence],
      [null as unknown as WireReceipt, held.sequence],
    ] as const)
      expect(await s.confirm(receipt, sequence)).toBeNull();
    expect(s.handle.begins.length).toBe(begins);
    // Control: the held write still confirms.
    expect(await s.confirm(held.receipt, held.sequence)).toMatchObject({ kind: 'confirmed' });
  });

  test('a reply that does not answer the confirm is null', async () => {
    const wraps: Record<string, ConfirmWrap> = {
      'other sequence': reencode((r) => ({ ...r, sequence: (r.sequence as number) + 1 })),
      'other request id': reencode((r) => ({ ...r, requestId: (r.requestId as number) + 1 })),
      'other revision': reencode((r) => ({
        ...r,
        summary: { ...(r.summary as object), revision: 9 },
      })),
      'not a reply': rewrite((b) => b.subarray(0, b.length - 1)),
      'refused reply': rewrite(
        () => encodeConfirmReply({ kind: 'refused', code: 'sequence', revision: 1 }) as Uint8Array
      ),
      control: rewrite((b) => b),
    };
    for (const [name, wrap] of Object.entries(wraps)) {
      const s = await session({ wrap });
      const held = await s.prepare(5);
      const out = await s.confirm(held.receipt, held.sequence);
      if (name === 'control') expect(out).toMatchObject({ kind: 'confirmed' });
      else expect([name, out]).toEqual([name, null]);
    }
  });

  test('a worker lost or killed during the confirm gives null', async () => {
    const ends: Record<string, string> = {};
    for (const how of ['lost', 'killed'] as const) {
      const wrap: ConfirmWrap = (real, worker) => async (ctx) => {
        if (how === 'lost') worker().crash();
        else worker().kill('elapsed-budget');
        return real(ctx);
      };
      const s = await session({ wrap });
      const held = await s.prepare(5);
      expect([how, await s.confirm(held.receipt, held.sequence)]).toEqual([how, null]);
      ends[how] = s.ends.at(-1) as string;
    }
    expect(ends).toEqual({ lost: 'confirm:worker-lost', killed: 'confirm:killed' });
  });

  test('a confirm past a maintenance budget by its final reading is null', async () => {
    const cpu = LIMITS.own.maintenanceCpuMicros;
    const elapsed = LIMITS.own.maintenanceElapsedMs;
    const readings: Record<string, NonNullable<WorkerScript['finalReading']>> = {
      'cpu at the budget': { cpuMicros: cpu },
      'no cpu reading': { cpuMicros: null },
      'late: elapsed at the budget': { elapsedMs: elapsed },
      control: { cpuMicros: cpu - 1, elapsedMs: elapsed - 1 },
    };
    const results: unknown[] = [];
    for (const [name, finalReading] of Object.entries(readings)) {
      // The worker keeps this script object: the reading applies from the confirm on.
      const script: { finalReading?: WorkerScript['finalReading'] } = {};
      const s = await session({ script: script as WorkerScript });
      const held = await s.prepare(5);
      script.finalReading = finalReading;
      const out = await s.confirm(held.receipt, held.sequence);
      results.push([name, out === null ? null : out.kind, s.ends.at(-1)]);
    }
    // The worker confirmed every time: only the final reading decides.
    expect(results).toEqual([
      ['cpu at the budget', null, 'confirm:completed'],
      ['no cpu reading', null, 'confirm:completed'],
      ['late: elapsed at the budget', null, 'confirm:completed'],
      ['control', 'confirmed', 'confirm:completed'],
    ]);
  });

  test('reply metadata and an operation end other than the expected ones give null', async () => {
    const receipt: WireReceipt = {
      requestId: 3,
      kind: 'edit',
      baseRevision: 4,
      revision: 5,
      outcome: 'accepted',
      contentDigest: 'ab'.repeat(32),
    };
    const reply = encodeConfirmReply({
      kind: 'confirmed',
      requestId: 3,
      sequence: 9,
      oldestSequence: 9,
      summary: {
        revision: 5,
        generation: 0,
        sheets: 1,
        formulaCells: null,
        workbookStale: false,
        staleSheets: 0,
        calcMode: 'auto',
        evaluations: 0,
        work: {
          compressedBytes: 2974,
          entries: 7,
          expandedBytes: 5454,
          xmlParts: 7,
          parsedElements: 129,
          cells: 1,
          peakXmlDecodeBytes: 3808,
        },
      },
    }) as Uint8Array;
    const meta = { status: 'ok', reason: 'none', revision: 5, replayBoundary: 0 } as const;
    const record = {
      cpuMicros: 10,
      cpuBudgetMicros: LIMITS.own.maintenanceCpuMicros,
      elapsedMs: 1,
      elapsedBudgetMs: LIMITS.own.maintenanceElapsedMs,
    };
    /** A runner that answers with these metadata and this end, as a worker could. */
    const stub = (m: Record<string, unknown>, end = 'completed', refuse = false) => {
      const ends: string[] = [];
      const deps = {
        runner: {
          enqueue: (request: OperationRequest) => {
            if (refuse) return undefined;
            const done = (async () => {
              await request.onReply(m as never, replayBody('job', new Uint8Array(20), [reply]));
              return { op: 1, end, record, reply: m, replyBytes: reply.length } as never;
            })();
            return { done } as never;
          },
        },
        limits: LIMITS,
        ioChunkBytes: CHUNK,
        ended: (command: string, result: { end: string }) => ends.push(`${command}:${result.end}`),
      } as unknown as MaintenanceDeps;
      return { deps, ends };
    };
    const cases: [string, Record<string, unknown>, string?, boolean?][] = [
      ['control', meta],
      ['status refused', { ...meta, status: 'refused' }],
      ['reason', { ...meta, reason: 'cancelled' }],
      ['revision', { ...meta, revision: 4 }],
      ['replay boundary', { ...meta, replayBoundary: 1 }],
      ['end refused', meta, 'refused'],
      ['end cancelled', meta, 'cancelled'],
      ['no slot', meta, 'completed', true],
    ];
    const results: unknown[] = [];
    for (const [name, m, end, refuse] of cases) {
      const { deps, ends } = stub(m, end, refuse);
      const out = await confirmJournalWrite(deps, receipt, 9);
      results.push([name, out === null ? null : out.kind, ends.join()]);
    }
    expect(results).toEqual([
      ['control', 'confirmed', 'confirm:completed'],
      ['status refused', null, 'confirm:completed'],
      ['reason', null, 'confirm:completed'],
      ['revision', null, 'confirm:completed'],
      ['replay boundary', null, 'confirm:completed'],
      ['end refused', null, 'confirm:refused'],
      ['end cancelled', null, 'confirm:cancelled'],
      ['no slot', null, ''],
    ]);
  });
});
