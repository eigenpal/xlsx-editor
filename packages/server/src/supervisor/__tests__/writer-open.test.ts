/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal load adapter (server task 2.3): a real durable journal over a small residency
// ledger, real command records from the worker processor, the real runner and transport, and the
// production writer handlers inside the fake executor's in-process capsule. Small synthetic
// workbooks from the fixture builder only. Each fault has a control.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  createJournalStorage,
  type JournalStorage,
  type ReplayInfo,
  storageLimits,
} from '../../journal/storage';
import type { JournalState, ReplayItem } from '../../journal/types';
import { MemoryRegionStore, tinyProfile } from '../../residency/__tests__/doubles';
import { layoutFor } from '../../residency/region-store';
import { StorageLedger } from '../../residency/storage-ledger';
import { InFlightBudget } from '../../transport/budget';
import { createManualClock, type ManualClock } from '../../transport/clock';
import { commandProcessor } from '../../workbook-command/worker';
import {
  type WriterHandlers,
  generationText,
  writerHandlers,
} from '../../workbook-writer/handlers';
import { openWriter } from '../../workbook-writer/writer';
import { openStreamBytes } from '../../workbook-wire/open';
import { decodeOpenSummary, encodeOpenSummary } from '../../workbook/protocol';
import type { CapsuleHandlers } from '../capsule';
import { type SupervisorLimitsInput, resolveSupervisorLimits } from '../limits';
import type { MaintenanceDeps } from '../maintenance';
import { openWorkerLink } from '../wiring';
import { openJournalWorkbook, writerOpenBound, writerOpenLimits } from '../writer-open';
import { FakeExecutor, TINY, type WorkerScript } from './fakes';

const CHUNK = 1024;
const JOB_BYTES = 64 * 1024;
const GEN = Uint8Array.from({ length: 16 }, (_, i) => (i * 29 + 3) & 255);
const GEN_TEXT = generationText(GEN) as string;
const book = () => buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });

/** TINY with a job channel that holds a small workbook and its journal. */
function limitsInput(jobBytes = JOB_BYTES, pageBytes = 256): SupervisorLimitsInput {
  const t = TINY.transport ?? {};
  return {
    ...TINY,
    transport: {
      ...t,
      maxPageBytes: pageBytes,
      channels: {
        ...(t.channels as object),
        job: { pageBytes, windowPages: 2, maxBodyBytes: jobBytes },
      },
    } as SupervisorLimitsInput['transport'],
  };
}

const enc = new TextEncoder();
const editBytes = (requestId: number, baseRevision: number, ref: string, value: number) =>
  enc.encode(
    JSON.stringify({
      protocol: 1,
      generation: GEN_TEXT,
      requestId,
      baseRevision,
      kind: 'edit',
      ops: [{ op: 'setCellValue', sheet: 'S', ref, value: { type: 'number', value } }],
    })
  );
const hexBytes = (hex: string) => Uint8Array.from(Buffer.from(hex, 'hex'));
async function* once(bytes: Uint8Array) {
  yield bytes;
}
const u53 = (n: number) => {
  const out = new Uint8Array(8);
  new DataView(out.buffer).setUint32(4, n);
  return out;
};

interface JournalPlan {
  /** Cell edits before an optional promotion: `[ref, value]`. A repeated value is a no-op. */
  readonly edits?: readonly (readonly [string, number])[];
  /** Write a compound checkpoint of the current revision and promote it. */
  readonly promote?: boolean;
  /** Edits after the promotion. */
  readonly after?: readonly (readonly [string, number])[];
}

/** A durable journal of `book()` with real command records, and the package of its base. */
async function journalOf(plan: JournalPlan = {}) {
  const profile = tinyProfile({
    activeStorageBytes: 16384,
    idleStorageBytes: 4096,
    ioChunkBytes: CHUNK,
    totalStorageBytes: 53248,
  });
  const ledger = new StorageLedger(new MemoryRegionStore(layoutFor(profile)), CHUNK);
  const reservation = ledger.reserve('active', 1);
  if (reservation === null) throw new Error('no region');
  const access = ledger.access(reservation);
  if (access === null) throw new Error('no access');
  const limits = storageLimits(CHUNK, 16384, { receiptLimit: 8 });
  if (limits === null) throw new Error('limits');
  const bytes = book();
  const made = await createJournalStorage(ledger, access, limits, {
    generation: GEN,
    writerToken: 1,
    upload: { declaredBytes: bytes.length, bytes: once(bytes) },
  });
  if (!made.ok) throw new Error(made.reason);
  const storage = made.storage;
  const opened = openWriter(bytes, 1);
  if (!opened.ok) throw new Error(opened.refusal);
  const writer = opened.writer;
  const processor = commandProcessor(writer, GEN_TEXT);
  if (processor === null) throw new Error('processor');
  let id = 0;
  const apply = async (edits: readonly (readonly [string, number])[]) => {
    for (const [ref, value] of edits) {
      const out = await processor.prepare(editBytes(++id, processor.revision, ref, value));
      if (out.kind !== 'prepared') throw new Error(JSON.stringify(out));
      const done = await storage.journal.commit({
        requestId: out.receipt.requestId,
        contentDigest: hexBytes(out.receipt.contentDigest),
        revision: out.receipt.revision,
        writerToken: 1,
        payload: out.record,
      });
      if (done.kind !== 'durable') throw new Error(JSON.stringify(done));
      if (!processor.confirm(done.sequence)) throw new Error('confirm');
    }
  };
  await apply(plan.edits ?? []);
  let pkg = bytes.length;
  if (plan.promote === true) {
    const image = writer.checkpoint();
    const snapshot = processor.snapshot();
    if (image === null || snapshot === null) throw new Error('checkpoint');
    const body = new Uint8Array(8 + snapshot.length + image.bytes.length);
    body.set(u53(snapshot.length), 0);
    body.set(snapshot, 8);
    body.set(image.bytes, 8 + snapshot.length);
    const written = await storage.journal.checkpoint({
      revision: image.revision,
      declaredBytes: body.length,
      bytes: once(body),
    });
    if (written.kind !== 'durable') throw new Error(JSON.stringify(written));
    // The test promotes as if both stacks were empty: only edits follow, which replay alike.
    const promoted = await storage.journal.promote(
      null,
      async ({ candidate, revision }) =>
        revision === image.revision &&
        candidate.base.revision === revision &&
        candidate.commands === 0
    );
    if (promoted.kind !== 'durable') throw new Error(JSON.stringify(promoted));
    pkg = image.bytes.length;
  }
  await apply(plan.after ?? []);
  processor.close();
  return { storage, pkg, revision: storage.journal.state.revision };
}

/** Wraps the open of each worker's writer handlers, for reply faults. */
type OpenWrap = (open: WriterHandlers['open']) => WriterHandlers['open'];

/** One fresh worker with the production writer handlers, and its maintenance runner. */
async function workerOf(
  options: { input?: SupervisorLimitsInput; script?: WorkerScript; wrap?: OpenWrap } = {}
) {
  const clock: ManualClock = createManualClock(1_000);
  const made: WriterHandlers[] = [];
  const handlers = (): CapsuleHandlers => {
    const w = writerHandlers({
      maxInputBytes: JOB_BYTES,
      maxPageBytes: 4096,
      maxChunkBytes: CHUNK,
    });
    made.push(w);
    const open = options.wrap?.(w.open) ?? w.open;
    return { open, view: w.view, write: w.write, confirm: w.confirm };
  };
  const exec = new FakeExecutor(clock, handlers, options.input ?? limitsInput());
  if (options.script !== undefined) exec.scripts.push(options.script);
  const started = exec.startResident({ mode: 0 });
  if (!started.ok) throw new Error(started.reason);
  const handle = exec.workers[0]!;
  const pump = async <T>(promise: Promise<T>): Promise<T> => {
    let done = false;
    void promise.finally(() => {
      done = true;
    });
    for (let i = 0; i < 2000 && !done; i++) {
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
  return {
    exec,
    handle,
    deps,
    made,
    ends,
    open: (storage: JournalStorage) => pump(openJournalWorkbook(deps, storage)),
  };
}

interface Patch {
  readonly info?: (info: ReplayInfo) => ReplayInfo;
  readonly replay?: (items: AsyncIterable<ReplayItem>) => AsyncIterable<ReplayItem>;
  readonly state?: (state: JournalState, calls: number) => JournalState;
}

/** The real storage with one fault in what the adapter reads. */
function patched(real: JournalStorage, patch: Patch): JournalStorage {
  let calls = 0;
  return {
    get bound() {
      return real.bound;
    },
    limits: real.limits,
    replayInfo: () => (patch.info ?? ((i) => i))(real.replayInfo()),
    journal: {
      get state() {
        const s = real.journal.state;
        return patch.state === undefined ? s : patch.state(s, ++calls);
      },
      generation: () => real.journal.generation(),
      replay: () => (patch.replay ?? ((r) => r))(real.journal.replay()),
    },
  } as unknown as JournalStorage;
}

/** The first base piece cut after `size` bytes, so a compound prefix spans two pieces. */
async function* recut(items: AsyncIterable<ReplayItem>, size: number): AsyncGenerator<ReplayItem> {
  let first = true;
  for await (const item of items) {
    if (item.kind !== 'base' || !first) {
      yield item;
      continue;
    }
    first = false;
    yield { ...item, bytes: item.bytes.slice(0, size) };
    yield { ...item, bytes: item.bytes.slice(size) };
  }
}

/** Work counts that pass the summary checks of the protocol. */
const WORK = {
  entries: 7,
  expandedBytes: 5476,
  xmlParts: 7,
  parsedElements: 131,
  cells: 2,
  peakXmlDecodeBytes: 3808,
};

/**
 * A worker that does not decode: it drains the body (or not) and answers with a fixed summary at
 * the request revision. The supervisor checks alone must refuse a stream that is not whole.
 */
const liar =
  (compressedBytes: number, read = true): OpenWrap =>
  () =>
  async (ctx) => {
    if (read)
      for (;;) {
        const r = await ctx.body.next();
        if (r.kind !== 'page') break;
        r.page.release();
      }
    else ctx.body.discard();
    const summary = {
      revision: ctx.revision,
      generation: 0 as const,
      sheets: 1,
      formulaCells: null,
      workbookStale: false,
      staleSheets: 0,
      calcMode: 'auto' as const,
      evaluations: 0 as const,
      work: { compressedBytes, ...WORK },
    };
    return { ok: true, bytes: encodeOpenSummary(summary)! };
  };

/** The first base piece with its first 8 bytes replaced by `prefix`. */
const withPrefix = (prefix: Uint8Array) =>
  async function* (items: AsyncIterable<ReplayItem>): AsyncGenerator<ReplayItem> {
    let first = true;
    for await (const item of items) {
      if (item.kind === 'base' && first) {
        first = false;
        const bytes = item.bytes.slice();
        bytes.set(prefix, 0);
        yield { ...item, bytes };
      } else yield item;
    }
  };

describe('openJournalWorkbook', () => {
  test('an upload base with no command opens at revision 1', async () => {
    const { storage, pkg } = await journalOf();
    const w = await workerOf();
    const summary = await w.open(storage);
    expect(summary).toMatchObject({ revision: 1, evaluations: 0, work: { compressedBytes: pkg } });
    expect(w.ends).toEqual(['open:completed']);
    expect(w.made[0]!.counters()).toMatchObject({ opens: 1, openRefusals: 0, replayed: 0 });
  });

  test('journaled commands replay, a no-op included, through small transport pages', async () => {
    const edits = [
      ['A1', 5],
      ['A1', 5],
      ['B1', 7],
    ] as const;
    const { storage, pkg, revision } = await journalOf({ edits });
    expect(revision).toBe(3); // The repeated value kept the revision.
    const w = await workerOf({ input: limitsInput(JOB_BYTES, 16) });
    expect(await w.open(storage)).toMatchObject({ revision: 3, work: { compressedBytes: pkg } });
    expect(w.made[0]!.counters()).toMatchObject({ opens: 1, replayed: 3 });
  });

  test('a promoted compound base opens with its snapshot, also split', async () => {
    for (const piece of [0, 3]) {
      const { storage, pkg, revision } = await journalOf({
        edits: [['A1', 9]],
        promote: true,
        after: [['B1', 4]],
      });
      expect(storage.replayInfo().base.origin).toBe('promoted');
      const source = piece === 0 ? storage : patched(storage, { replay: (r) => recut(r, piece) });
      const w = await workerOf();
      const summary = await w.open(source);
      // The work count is that of the package after the receipt snapshot.
      expect([piece, summary]).toMatchObject([piece, { revision, work: { compressedBytes: pkg } }]);
      expect(w.made[0]!.counters()).toMatchObject({ replayed: 1 });
    }
  });

  test('replay faults stop the stream before its end frame', async () => {
    const cases: Record<string, Patch> = {
      'bad compound prefix': { info: (i) => ({ ...i, base: { ...i.base, origin: 'promoted' } }) },
      'more commands than the state': {
        info: (i) => ({ ...i, replay: { ...i.replay, commands: i.replay.commands + 1 } }),
      },
      'a dropped command': {
        replay: async function* (items) {
          let commands = 0;
          for await (const item of items) if (item.kind !== 'command' || ++commands < 2) yield item;
        },
      },
      'a replay failure': {
        replay: async function* (items) {
          for await (const item of items) {
            if (item.kind === 'command') {
              yield { kind: 'failed', reason: 'read' };
              return;
            }
            yield item;
          }
        },
      },
      'a corrupt record': {
        replay: async function* (items) {
          for await (const item of items) {
            if (item.kind !== 'command') yield item;
            else {
              const payload = item.payload.slice();
              payload[payload.length - 3] ^= 1;
              yield { ...item, payload };
            }
          }
        },
      },
      'the journal moved': {
        state: (s, calls) => (calls > 1 ? { ...s, sequence: s.sequence + 1 } : s),
      },
      control: {},
    };
    const ends: string[][] = [];
    for (const [name, patch] of Object.entries(cases)) {
      const { storage, revision } = await journalOf({
        edits: [
          ['A1', 5],
          ['B1', 6],
        ],
      });
      const w = await workerOf();
      const summary = await w.open(patched(storage, patch));
      if (name === 'control') expect(summary).toMatchObject({ revision });
      else {
        expect([name, summary]).toEqual([name, null]);
        ends.push([name, w.ends.join()]);
      }
    }
    // A body that fails ends the operation as cancelled; only the worker's own refusal and a
    // journal that moved after the worker replied complete it.
    expect(ends).toEqual([
      ['bad compound prefix', 'open:cancelled'],
      ['more commands than the state', 'open:cancelled'],
      ['a dropped command', 'open:cancelled'],
      ['a replay failure', 'open:cancelled'],
      ['a corrupt record', 'open:refused'],
      ['the journal moved', 'open:completed'],
    ]);
  });

  test('a closed journal or a base past the job channel starts nothing', async () => {
    const { storage } = await journalOf();
    const small = await workerOf({ input: limitsInput(1024, 256) });
    const bound = writerOpenBound(storage.replayInfo(), writerOpenLimits(small.deps, storage));
    expect(bound).toBeNull();
    expect(await small.open(storage)).toBeNull();
    const closed = await workerOf();
    const stub = patched(storage, { state: (s) => ({ ...s, closed: true }) });
    expect(await closed.open(stub)).toBeNull();
    for (const w of [small, closed]) {
      expect(w.handle.begins.length).toBe(0);
      expect(w.ends).toEqual([]);
    }
    // Control: the same journal fits the default job channel.
    const fits = await workerOf();
    const info = storage.replayInfo();
    const base = openStreamBytes(info.base.bodyBytes, Math.ceil(info.base.bodyBytes / CHUNK));
    expect(writerOpenBound(info, writerOpenLimits(fits.deps, storage))).toBe(base);
    expect(info.replay.bytes).toBe(0);
  });

  test('a load past its budget by the final reading is over-budget; inside it opens', async () => {
    for (const over of [true, false]) {
      const { storage } = await journalOf({ edits: [['A1', 3]] });
      const resolved = resolveSupervisorLimits(limitsInput());
      if (!resolved.ok) throw new Error(resolved.reason);
      const limit = resolved.value.own.maintenanceCpuMicros;
      const w = await workerOf({
        script: { finalReading: { cpuMicros: over ? limit : limit - 1 } },
      });
      const out = await w.open(storage);
      if (over) expect(out).toBe('over-budget');
      else expect(out).toMatchObject({ revision: 2 });
    }
  });

  test('a worker lost in the stream closes the replay; the open fails', async () => {
    const { storage } = await journalOf({ edits: [['A1', 3]] });
    const w = await workerOf();
    let closed = false;
    const stub = patched(storage, {
      replay: async function* (items) {
        try {
          for await (const item of items) {
            if (item.kind === 'command') w.handle.crash();
            yield item;
          }
        } finally {
          closed = true;
        }
      },
    });
    expect(await w.open(stub)).toBeNull();
    expect(closed).toBe(true);
    expect(w.ends).toEqual(['open:worker-lost']);
  });

  test('a reply that does not match the journal is refused', async () => {
    const shift =
      (field: 'compressedBytes' | 'revision', by: number): OpenWrap =>
      (open) =>
      async (ctx) => {
        const r = await open(ctx);
        if (!r.ok) return r;
        const s = decodeOpenSummary(r.bytes)!;
        const changed =
          field === 'revision'
            ? { ...s, revision: s.revision + by }
            : { ...s, work: { ...s.work, compressedBytes: s.work.compressedBytes + by } };
        return { ok: true, bytes: encodeOpenSummary(changed)! };
      };
    const version: OpenWrap = (open) => async (ctx) => {
      const r = await open(ctx);
      if (!r.ok) return r;
      const bytes = r.bytes.slice();
      bytes[4] = (bytes[4] as number) + 1;
      return { ok: true, bytes };
    };
    const wraps: Record<string, OpenWrap> = {
      'work count': shift('compressedBytes', 1),
      'summary revision': shift('revision', 1),
      'protocol version': version,
      control: shift('compressedBytes', 0),
    };
    for (const [name, wrap] of Object.entries(wraps)) {
      const { storage, revision } = await journalOf({ edits: [['A1', 3]] });
      const w = await workerOf({ wrap });
      const out = await w.open(storage);
      if (name === 'control') expect(out).toMatchObject({ revision });
      else expect([name, out]).toEqual([name, null]);
    }
  });

  test('a worker that does not decode cannot make a stream that is not whole count', async () => {
    const last = async function* (
      items: AsyncIterable<ReplayItem>,
      change: (item: Extract<ReplayItem, { kind: 'command' }>) => ReplayItem[]
    ): AsyncGenerator<ReplayItem> {
      let held: Extract<ReplayItem, { kind: 'command' }> | null = null;
      for await (const item of items) {
        if (item.kind !== 'command') yield item;
        else {
          if (held !== null) yield held;
          held = item;
        }
      }
      if (held !== null) yield* change(held);
    };
    const results: unknown[] = [];
    for (const name of [
      'control',
      'no read',
      'revision kept',
      'extra command',
      'snapshot past the body',
      'compound control',
    ] as const) {
      const compound = name === 'snapshot past the body' || name === 'compound control';
      const { storage, pkg } = await journalOf(
        compound
          ? { edits: [['A1', 5]], promote: true, after: [['B1', 6]] }
          : {
              edits: [
                ['A1', 5],
                ['B1', 6],
              ],
            }
      );
      const body = storage.replayInfo().base.bodyBytes;
      const patch: Patch =
        name === 'revision kept'
          ? { replay: (r) => last(r, (c) => [{ ...c, revision: c.revision - 1 }]) }
          : name === 'extra command'
            ? { replay: (r) => last(r, (c) => [c, { ...c, sequence: c.sequence + 1 }]) }
            : name === 'snapshot past the body'
              ? { replay: withPrefix(u53(body)) }
              : {};
      const w = await workerOf({
        wrap: liar(name === 'snapshot past the body' ? body : pkg, name !== 'no read'),
      });
      const out = await w.open(patched(storage, patch));
      results.push([name, out === null ? null : typeof out === 'object' ? 'summary' : out]);
    }
    expect(results).toEqual([
      ['control', 'summary'],
      ['no read', null],
      ['revision kept', null],
      ['extra command', null],
      ['snapshot past the body', null],
      ['compound control', 'summary'],
    ]);
  });
});
