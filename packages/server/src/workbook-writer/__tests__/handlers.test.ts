/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The writer handlers of one worker (server task 2.3), called directly over in-memory bodies.
// The writer and the committed view are real. The processor, the open stream decoder and the
// write codecs are small typed fakes that follow their contracts, so each session rule has a
// direct control: publish only after a verified end, views see committed revisions only, and
// every fault after a prepare drops the session. Small synthetic workbooks only.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { replayBody } from '../../supervisor/replay-body';
import { type ReadableWorkbook, workbookSummary } from '../../workbook/handlers';
import {
  OPEN_SUMMARY_BYTES,
  type OpenReply,
  type ViewQuery,
  decodeOpenSummary,
  encodeViewQuery,
} from '../../workbook/protocol';
import { decodeViewPage } from '../../workbook/view-page';
import {
  type ConfirmReplyShape,
  type HandlerProcessor,
  type OpenHeadShape,
  type OpenLimitsShape,
  type OpenResultShape,
  type OpenSinkShape,
  type WriterHandlerPorts,
  type WriterHandlers,
  createWriterHandlers,
  generationText,
} from '../handler-core';
import type { PendingTicket, WriterInput } from '../types';
import { readableRevision } from '../reader';
import { type WorkbookWriter, type WriterView, openWriter } from '../writer';

const enc = new TextEncoder();
const dec = new TextDecoder();
const signal = new AbortController().signal;
const body = (pages: Uint8Array[], channel: 'job' | 'edit' = 'job') =>
  replayBody(channel, new Uint8Array(28), pages);
const LIMITS = { maxInputBytes: 64 * 1024, maxPageBytes: 4096 };
const GEN = Uint8Array.from({ length: 16 }, (_, i) => i * 17);
const book = () =>
  buildXlsx({ calcPr: 'calcId="191029"', sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] });

/** A test command: set A1 of sheet S to `v` on `base`. `dup`: the stored receipt. */
interface Cmd {
  id: number;
  base: number;
  v: number;
  dup?: boolean;
}
const cmd = (x: Cmd) => enc.encode(JSON.stringify(x));
const input = (x: Cmd): WriterInput => ({
  kind: 'edit',
  baseRevision: x.base,
  ops: [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: x.v } }],
  selectionBefore: null,
  selectionAfter: null,
});

type Outcome =
  | {
      kind: 'prepared';
      receipt: { requestId: number; baseRevision: number; revision: number };
      record: Uint8Array;
    }
  | { kind: 'duplicate'; receipt: { requestId: number } }
  | { kind: 'refused'; code: string; revision: number };

/** Faults that the fake processor injects. */
interface Faults {
  closeOnPrepare?: boolean;
  confirmFails?: boolean;
  badReceipt?: boolean;
  replayFailsAt?: number;
  refuseProcessor?: boolean;
  /** Runs when a prepare starts: an abort, or a replacing open. */
  onPrepare?: () => unknown;
  /** Replay keeps the old journal sequence. */
  staleSequence?: boolean;
}

/** A processor over a real writer, with the contract states. Test commands are JSON. */
class FakeProcessor implements HandlerProcessor<Outcome> {
  state: 'ready' | 'working' | 'pending' | 'closed' = 'ready';
  lastSequence = 0;
  lastRequestId = 0;
  private ticket: PendingTicket | null = null;
  replays = 0;
  constructor(
    readonly writer: WorkbookWriter,
    readonly generation: string,
    readonly snapshot: Uint8Array | undefined,
    private readonly faults: Faults
  ) {}
  get revision(): number {
    return this.writer.revision;
  }
  async prepare(bytes: Uint8Array): Promise<Outcome> {
    if (this.state !== 'ready')
      return { kind: 'refused', code: this.state === 'closed' ? 'closed' : 'busy', revision: 0 };
    await this.faults.onPrepare?.();
    const x = JSON.parse(dec.decode(bytes)) as Cmd;
    if (x.dup) return { kind: 'duplicate', receipt: { requestId: x.id } };
    if (this.faults.closeOnPrepare) {
      this.close();
      return { kind: 'refused', code: 'disposed', revision: this.revision };
    }
    const p = this.writer.prepare(input(x));
    if (!p.ok) return { kind: 'refused', code: 'store-refused', revision: this.revision };
    this.ticket = p.ticket;
    this.state = 'pending';
    const revision = this.faults.badReceipt ? p.revision + 5 : p.revision;
    return {
      kind: 'prepared',
      receipt: { requestId: x.id, baseRevision: p.baseRevision, revision },
      record: bytes.slice(),
    };
  }
  confirm(sequence: number): boolean {
    if (this.state !== 'pending' || this.ticket === null || this.faults.confirmFails) {
      this.close();
      return false;
    }
    const done = this.writer.commit(this.ticket, { sequence });
    this.ticket = null;
    if (!done.ok) {
      this.close();
      return false;
    }
    this.lastSequence = sequence;
    this.state = 'ready';
    return true;
  }
  abandon(): void {
    if (this.ticket !== null) this.writer.abandon(this.ticket);
    this.ticket = null;
    if (this.state === 'pending') this.state = 'ready';
  }
  async replay(
    record: Uint8Array,
    e: { sequence: number; requestId: number; revision: number }
  ): Promise<boolean> {
    this.replays++;
    if (this.faults.replayFailsAt === this.replays) {
      this.close();
      return false;
    }
    const x = JSON.parse(dec.decode(record)) as Cmd;
    const outcome = e.revision === x.base ? 'no-op' : 'accepted';
    const r = this.writer.replay(input(x), { revision: e.revision, outcome, sequence: e.sequence });
    if (!r.ok) {
      this.close();
      return false;
    }
    if (!this.faults.staleSequence) this.lastSequence = e.sequence;
    return true;
  }
  close(): void {
    this.abandon();
    this.state = 'closed';
    this.writer.dispose();
  }
}

/** The script of one fake open stream. The decoder runs it at `finish`. */
interface Script {
  head?: Partial<OpenHeadShape>;
  pkg?: Uint8Array;
  snapshot?: Uint8Array | null;
  commands?: { sequence: number; revision: number; requestId: number; payload: Uint8Array }[];
  /** Refuse at the first push. */
  pushRefusal?: string;
  /** Report ok at the first push (as after an `end` frame). */
  pushOk?: boolean;
  finalRevision?: number;
  /** Refuse after the base and the commands, as at a bad `end` frame. */
  endRefusal?: string;
  /** Run before the base, after the base, and before the result: a teardown or another open. */
  beforeBase?: () => unknown;
  afterBase?: () => unknown;
  beforeEnd?: () => unknown;
}

function fixture(faults: Faults = {}, encodeNull = false) {
  const made: FakeProcessor[] = [];
  /** The receipt window that each processor got. */
  const windows: number[] = [];
  const writers: WorkbookWriter[] = [];
  const decoders: { limits: OpenLimitsShape; pushes: number }[] = [];
  let script: Script = {};
  const run = async (sink: OpenSinkShape): Promise<OpenResultShape> => {
    const head = {
      generation: GEN,
      checkpointRevision: 1,
      checkpointEndSequence: 0,
      receiptWindow: 1024,
      ...script.head,
    };
    await script.beforeBase?.();
    if (!(await sink.base(head, script.pkg ?? book(), script.snapshot ?? null)))
      return { ok: false, reason: 'sink-refused' };
    await script.afterBase?.();
    const commands = script.commands ?? [];
    for (const one of commands)
      if (!(await sink.command(one))) return { ok: false, reason: 'sink-refused' };
    if (script.endRefusal) return { ok: false, reason: script.endRefusal };
    await script.beforeEnd?.();
    return {
      ok: true,
      commands: commands.length,
      lastSequence: commands.at(-1)?.sequence ?? head.checkpointEndSequence,
      finalRevision: script.finalRevision ?? commands.at(-1)?.revision ?? head.checkpointRevision,
    };
  };
  const ports: WriterHandlerPorts<Outcome> = {
    openWriter(bytes, revision) {
      const r = openWriter(bytes, revision);
      if (r.ok) writers.push(r.writer);
      return r;
    },
    processor(writer, generation, options) {
      if (faults.refuseProcessor) return null;
      const p = new FakeProcessor(writer, generation, options.snapshot, faults);
      made.push(p);
      windows.push(options.receiptWindow);
      return p;
    },
    openDecoder(limits, sink) {
      const d = { limits, pushes: 0 };
      decoders.push(d);
      // A lax decoder: after its first result it repeats it, so the handler's own checks show.
      let first: OpenResultShape | null = null;
      return {
        async push() {
          d.pushes++;
          if (first !== null) return first;
          if (script.pushRefusal) return { ok: false, reason: script.pushRefusal };
          first = script.pushOk ? await run(sink) : null;
          return first;
        },
        finish: () => run(sink),
      };
    },
    encodeWriteReply: (o) =>
      encodeNull && o.kind === 'prepared' ? null : enc.encode(JSON.stringify(o)),
    decodeConfirmBody(bytes) {
      const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      return { requestId: v.getFloat64(0), sequence: v.getFloat64(8) };
    },
    encodeConfirmReply: (r: ConfirmReplyShape) => enc.encode(JSON.stringify(r)),
    writeInputMaxBytes: 1024,
    writeReplyMaxBytes: 2048,
    recordMaxBytes: 1024,
    confirmBodyBytes: 16,
    confirmReplyBytes: 256,
  };
  const h = createWriterHandlers(LIMITS, ports);
  return {
    h,
    made,
    windows,
    writers,
    decoders,
    setScript: (s: Script) => {
      script = s;
    },
  };
}

const openCtx = (revision = 1, pages: Uint8Array[] = [new Uint8Array(8)], limit = 4096) => ({
  revision,
  body: body(pages),
  signal,
  limitBytes: limit,
});
const writeCtx = (x: Cmd | Uint8Array, limit = 4096, s = signal) => ({
  revision: 0,
  body: body([x instanceof Uint8Array ? x : cmd(x)], 'edit'),
  signal: s,
  limitBytes: limit,
});
function confirmBody(requestId: number, sequence: number): Uint8Array {
  const out = new Uint8Array(16);
  const v = new DataView(out.buffer);
  v.setFloat64(0, requestId);
  v.setFloat64(8, sequence);
  return out;
}
const confirmCtx = (revision: number, requestId: number, sequence: number, limit = 4096) => ({
  revision,
  body: body([confirmBody(requestId, sequence)], 'job'),
  signal,
  limitBytes: limit,
});
const json = (r: { ok: boolean; bytes?: Uint8Array }) =>
  r.ok ? JSON.parse(dec.decode(r.bytes as Uint8Array)) : r;

const AREA = { r0: 0, c0: 0, r1: 0, c1: 0 };
/** The page of A1 at `revision`: its value, or the refusal. */
async function a1(h: WriterHandlers, revision: number): Promise<unknown> {
  const q: ViewQuery = { revision, generation: 0, sheet: 0, area: AREA, maxCells: 4, after: null };
  const reply = await h.view({
    revision,
    body: body([encodeViewQuery(q) as Uint8Array]),
    signal,
    limitBytes: 4096,
  });
  if (!reply.ok) return reply;
  const page = decodeViewPage(reply.bytes, q);
  if (page?.ok !== true) return page;
  return page.cells[0]?.value;
}
const num = (value: number) => ({ kind: 'number', value });
const NO_BOOK = (revision: number) => ({ ok: false, refusal: 'no-workbook', revision });

describe('open', () => {
  test('replays the commands, then publishes the final revision with the original work', async () => {
    const f = fixture();
    f.setScript({
      commands: [
        { sequence: 4, revision: 2, requestId: 1, payload: cmd({ id: 1, base: 1, v: 7 }) },
        { sequence: 5, revision: 2, requestId: 2, payload: cmd({ id: 2, base: 2, v: 7 }) },
        { sequence: 9, revision: 3, requestId: 3, payload: cmd({ id: 3, base: 2, v: 8 }) },
      ],
    });
    const pages = [new Uint8Array(5), new Uint8Array(7)];
    const reply = await f.h.open(openCtx(3, pages));
    expect(reply.ok).toBe(true);
    const summary = decodeOpenSummary((reply as { bytes: Uint8Array }).bytes) as OpenReply;
    expect([summary.revision, summary.sheets, summary.evaluations]).toEqual([3, 1, 0]);
    expect(summary.work.compressedBytes).toBe(book().byteLength);
    expect(await a1(f.h, 3)).toEqual(num(8));
    expect(f.made[0]?.generation).toBe(generationText(GEN) as string);
    expect(f.decoders[0]?.pushes).toBe(2);
    expect(f.decoders[0]?.limits).toEqual({
      maxStreamBytes: LIMITS.maxInputBytes,
      maxBodyBytes: LIMITS.maxInputBytes,
      maxChunkBytes: 1024 * 1024,
      maxRecordBytes: 1024,
      expectedRevision: 3,
    });
    expect(f.h.counters()).toMatchObject({ opens: 1, openRefusals: 0, replayed: 3 });
  });

  test('gives the processor the receipt window of the stream', async () => {
    const f = fixture();
    f.setScript({ head: { receiptWindow: 8 } });
    expect((await f.h.open(openCtx(1))).ok).toBe(true);
    expect(f.windows).toEqual([8]);
  });

  test('passes a compound snapshot to the processor', async () => {
    const f = fixture();
    const snapshot = Uint8Array.of(1, 2, 3);
    f.setScript({ head: { checkpointRevision: 4 }, snapshot });
    expect((await f.h.open(openCtx(4))).ok).toBe(true);
    expect(f.made[0]?.snapshot).toEqual(snapshot);
    expect(await a1(f.h, 4)).toEqual(num(1));
  });

  const refusals: [string, Script, Faults, number?][] = [
    ['a decoder refusal', { pushRefusal: 'digest' }, {}],
    ['an unreadable package', { pkg: enc.encode('not a package') }, {}],
    ['a generation of another size', { head: { generation: new Uint8Array(15) } }, {}],
    ['a negative checkpoint end sequence', { head: { checkpointEndSequence: -1 } }, {}],
    ['a fractional checkpoint end sequence', { head: { checkpointEndSequence: 1.5 } }, {}],
    ['no receipt window', { head: { receiptWindow: undefined } }, {}],
    ['a receipt window of 0', { head: { receiptWindow: 0 } }, {}],
    ['a receipt window past the journal bound', { head: { receiptWindow: 1025 } }, {}],
    ['a fractional receipt window', { head: { receiptWindow: 8.5 } }, {}],
    ['a refused processor', {}, { refuseProcessor: true }],
    ['a refused replay', { commands: [] }, { replayFailsAt: 1 }],
    ['an end at another revision', { finalRevision: 2 }, {}, 1],
    ['a refused end frame', { endRefusal: 'identity' }, {}],
    ['a replay that keeps the sequence', { commands: [] }, { staleSequence: true }, 2],
    ['a processor at another revision', { finalRevision: 2 }, {}, 2],
  ];
  for (const [name, script, faults, revision = 1] of refusals)
    test(`${name} publishes nothing and closes what it built`, async () => {
      const f = fixture(faults);
      if (name === 'a refused replay' || name === 'a replay that keeps the sequence')
        script.commands = [
          { sequence: 1, revision: 2, requestId: 1, payload: cmd({ id: 1, base: 1, v: 2 }) },
        ];
      f.setScript(script);
      expect(await f.h.open(openCtx(revision))).toEqual({ ok: false, reason: 'invalid' });
      expect(await a1(f.h, revision)).toEqual(NO_BOOK(revision));
      expect(f.writers.every((w) => w.state === 'disposed')).toBe(true);
      expect(f.made.every((p) => p.state === 'closed')).toBe(true);
      expect(f.h.counters().openRefusals).toBe(1);
    });

  test('a failed open drops the earlier session', async () => {
    const f = fixture();
    expect((await f.h.open(openCtx(1))).ok).toBe(true);
    f.setScript({ pushRefusal: 'truncated' });
    expect((await f.h.open(openCtx(1))).ok).toBe(false);
    expect(f.writers[0]?.state).toBe('disposed');
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
  });

  test('refuses bytes after a final result, a stream above the bound and a small reply', async () => {
    const f = fixture();
    f.setScript({ pushOk: true });
    const twice = await f.h.open(openCtx(1, [new Uint8Array(4), new Uint8Array(4)]));
    expect(twice).toEqual({ ok: false, reason: 'invalid' });
    expect(f.writers[0]?.state).toBe('disposed');
    f.setScript({});
    const big = await f.h.open(openCtx(1, [new Uint8Array(LIMITS.maxInputBytes + 1)]));
    expect(big).toEqual({ ok: false, reason: 'too-large' });
    expect(await f.h.open(openCtx(1, undefined, OPEN_SUMMARY_BYTES - 1))).toEqual({
      ok: false,
      reason: 'too-large',
    });
    expect(f.writers.length).toBe(1);
  });

  test('an abort during the stream throws and closes what it built', async () => {
    const f = fixture();
    const abort = new AbortController();
    // The first page ends the stream as verified; the abort arrives with the second.
    f.setScript({ pushOk: true });
    let fed = 0;
    const pages = {
      ...body([]),
      declaredMaxBytes: 64,
      next: async () => {
        fed++;
        if (fed === 2) abort.abort();
        return fed <= 2
          ? {
              kind: 'page' as const,
              page: { bytes: new Uint8Array(4), length: 4, release: () => true },
            }
          : { kind: 'end' as const };
      },
    };
    await expect(
      f.h.open({ revision: 1, body: pages, signal: abort.signal, limitBytes: 4096 })
    ).rejects.toThrow('cancelled');
    expect([f.writers.length, f.writers[0]?.state, f.made[0]?.state]).toEqual([
      1,
      'disposed',
      'closed',
    ]);
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
  });
});

describe('open: an open that loses its epoch', () => {
  const two = [
    { sequence: 4, revision: 2, requestId: 1, payload: cmd({ id: 1, base: 1, v: 7 }) },
    { sequence: 5, revision: 3, requestId: 2, payload: cmd({ id: 2, base: 2, v: 8 }) },
  ];

  test('a teardown before the base opens no writer', async () => {
    const f = fixture();
    f.setScript({ commands: two, beforeBase: () => f.h.close() });
    expect(await f.h.open(openCtx(3))).toEqual({ ok: false, reason: 'invalid' });
    expect([f.writers.length, f.made.length]).toEqual([0, 0]);
    expect(await a1(f.h, 3)).toEqual(NO_BOOK(3));
  });

  test('a teardown after the base replays no command and closes what it built', async () => {
    const f = fixture();
    f.setScript({ commands: two, afterBase: () => f.h.close() });
    expect(await f.h.open(openCtx(3))).toEqual({ ok: false, reason: 'invalid' });
    expect([f.made[0]?.replays, f.made[0]?.state, f.writers[0]?.state]).toEqual([
      0,
      'closed',
      'disposed',
    ]);
    expect(await a1(f.h, 3)).toEqual(NO_BOOK(3));
  });

  test('a teardown after the last command publishes nothing', async () => {
    const f = fixture();
    f.setScript({ commands: two, beforeEnd: () => f.h.close() });
    expect(await f.h.open(openCtx(3))).toEqual({ ok: false, reason: 'invalid' });
    expect([f.made[0]?.replays, f.made[0]?.state]).toEqual([2, 'closed']);
    expect(await a1(f.h, 3)).toEqual(NO_BOOK(3));
    expect(f.h.counters()).toMatchObject({ openRefusals: 1 });
  });

  test('the control: the same stream with no teardown publishes revision 3', async () => {
    const f = fixture();
    f.setScript({ commands: two });
    expect((await f.h.open(openCtx(3))).ok).toBe(true);
    expect(await a1(f.h, 3)).toEqual(num(8));
  });
});

describe('write and confirm', () => {
  async function ready(faults: Faults = {}, encodeNull = false) {
    const f = fixture(faults, encodeNull);
    expect((await f.h.open(openCtx(1))).ok).toBe(true);
    return f;
  }

  test('a prepared command is visible only after its confirm', async () => {
    const f = await ready();
    const w = json(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 })));
    expect(w).toMatchObject({ kind: 'prepared', receipt: { requestId: 1, revision: 2 } });
    expect(await a1(f.h, 1)).toEqual(num(1));
    expect(await a1(f.h, 2)).toMatchObject({ ok: false, refusal: 'stale-revision', revision: 1 });
    const done = json(await f.h.confirm(confirmCtx(2, 1, 7)));
    expect(done).toMatchObject({ kind: 'confirmed', requestId: 1, sequence: 7, oldestSequence: 7 });
    expect(done.summary).toMatchObject({ revision: 2, sheets: 1, evaluations: 0 });
    expect(await a1(f.h, 2)).toEqual(num(5));
    expect(f.h.counters()).toMatchObject({ writes: 1, prepared: 1, confirms: 1, disposals: 0 });
  });

  test('a no-op keeps the revision', async () => {
    const f = await ready();
    const w = json(await f.h.write(writeCtx({ id: 1, base: 1, v: 1 })));
    expect(w.receipt).toMatchObject({ baseRevision: 1, revision: 1 });
    expect(json(await f.h.confirm(confirmCtx(1, 1, 3))).summary.revision).toBe(1);
    expect(await a1(f.h, 1)).toEqual(num(1));
  });

  test('duplicates and refusals pass through and hold nothing', async () => {
    const f = await ready();
    expect(json(await f.h.write(writeCtx({ id: 1, base: 1, v: 5, dup: true }))).kind).toBe(
      'duplicate'
    );
    expect(json(await f.h.write(writeCtx({ id: 1, base: 9, v: 5 })))).toMatchObject({
      kind: 'refused',
      code: 'store-refused',
    });
    expect(json(await f.h.confirm(confirmCtx(1, 1, 3)))).toMatchObject({
      kind: 'refused',
      code: 'not-pending',
    });
    expect(f.h.counters()).toMatchObject({ duplicates: 1, refused: 1, confirmRefusals: 1 });
  });

  test('refuses before the processor: reply room, input bound, an empty body, no session', async () => {
    const f = await ready();
    expect(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }, 2047))).toEqual({
      ok: false,
      reason: 'too-large',
    });
    expect(await f.h.write(writeCtx(new Uint8Array(1025)))).toEqual({
      ok: false,
      reason: 'too-large',
    });
    expect(await f.h.write(writeCtx(new Uint8Array(0)))).toEqual({ ok: false, reason: 'invalid' });
    expect(f.made[0]?.state).toBe('ready');
    const fresh = fixture();
    expect(await fresh.h.write(writeCtx({ id: 1, base: 1, v: 5 }))).toEqual({
      ok: false,
      reason: 'invalid',
    });
  });

  test('a prepared reply that cannot be encoded drops the session', async () => {
    const f = await ready({}, true);
    expect(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }))).toEqual({
      ok: false,
      reason: 'invalid',
    });
    expect(f.made[0]?.state).toBe('closed');
    expect(f.writers[0]?.state).toBe('disposed');
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
    expect(f.h.counters()).toMatchObject({ writeFaults: 1, disposals: 1 });
  });

  test('a receipt that breaks the revision rule drops the session', async () => {
    const f = await ready({ badReceipt: true });
    expect(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }))).toEqual({
      ok: false,
      reason: 'invalid',
    });
    expect(f.writers[0]?.state).toBe('disposed');
  });

  test('an abort during the prepare throws and drops the session', async () => {
    const abort = new AbortController();
    const f = await ready({ onPrepare: () => abort.abort() });
    const p = f.h.write(writeCtx({ id: 1, base: 1, v: 5 }, 4096, abort.signal));
    await expect(p).rejects.toThrow('cancelled');
    expect(f.writers[0]?.state).toBe('disposed');
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
  });

  test('a write whose session a new open replaced leaves the new session alone', async () => {
    let h: WriterHandlers | null = null;
    const f = await ready({ onPrepare: () => (h as WriterHandlers).open(openCtx(1)) });
    h = f.h;
    expect(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }))).toEqual({
      ok: false,
      reason: 'invalid',
    });
    expect([f.writers[0]?.state, f.writers[1]?.state]).toEqual(['disposed', 'ready']);
    expect(await a1(f.h, 1)).toEqual(num(1));
    expect(f.h.counters()).toMatchObject({ writeFaults: 1, disposals: 0 });
  });

  test('an abort before the prepare throws and keeps the session', async () => {
    const f = await ready();
    const abort = new AbortController();
    abort.abort();
    await expect(f.h.write(writeCtx({ id: 1, base: 1, v: 5 }, 4096, abort.signal))).rejects.toThrow(
      'cancelled'
    );
    expect([f.made[0]?.state, await a1(f.h, 1)]).toEqual(['ready', num(1)]);
  });

  test('a processor that closes itself drops the session and its reply passes', async () => {
    const f = await ready({ closeOnPrepare: true });
    expect(json(await f.h.write(writeCtx({ id: 1, base: 1, v: 5 })))).toMatchObject({
      kind: 'refused',
      code: 'disposed',
    });
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
    expect(f.h.counters().disposals).toBe(1);
  });

  const confirmFaults: [string, (h: WriterHandlers) => Promise<unknown>, string][] = [
    ['another request', (h) => h.confirm(confirmCtx(2, 9, 7)), 'request-mismatch'],
    ['another revision', (h) => h.confirm(confirmCtx(3, 1, 7)), 'revision'],
    ['an old sequence', (h) => h.confirm(confirmCtx(2, 1, 0)), 'sequence'],
    ['a fractional sequence', (h) => h.confirm(confirmCtx(2, 1, 1.5)), 'sequence'],
  ];
  for (const [name, call, code] of confirmFaults)
    test(`a confirm of ${name} is refused and drops the session`, async () => {
      const f = await ready();
      await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }));
      expect(json((await call(f.h)) as { ok: boolean })).toEqual({
        kind: 'refused',
        code,
        revision: 1,
      });
      expect(f.writers[0]?.state).toBe('disposed');
      expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
    });

  test('a failed processor confirm, a bad body or a small reply drops the session', async () => {
    const f = await ready({ confirmFails: true });
    await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }));
    expect(json(await f.h.confirm(confirmCtx(2, 1, 7)))).toMatchObject({ code: 'disposed' });
    const g = await ready();
    await g.h.write(writeCtx({ id: 1, base: 1, v: 5 }));
    const short = { ...confirmCtx(2, 1, 7), body: body([new Uint8Array(15)]) };
    expect(await g.h.confirm(short)).toEqual({ ok: false, reason: 'invalid' });
    expect(g.writers[0]?.state).toBe('disposed');
    const k = await ready();
    await k.h.write(writeCtx({ id: 1, base: 1, v: 5 }));
    expect(await k.h.confirm(confirmCtx(2, 1, 7, 255))).toEqual({
      ok: false,
      reason: 'too-large',
    });
    expect(k.writers[0]?.state).toBe('disposed');
  });

  test('close abandons a held command and disposes the writer', async () => {
    const f = await ready();
    await f.h.write(writeCtx({ id: 1, base: 1, v: 5 }));
    f.h.close();
    expect([f.made[0]?.state, f.writers[0]?.state]).toEqual(['closed', 'disposed']);
    expect(await a1(f.h, 1)).toEqual(NO_BOOK(1));
    expect(f.h.counters().disposals).toBe(0);
  });
});

describe('shared parts', () => {
  test('the generation is 32 lowercase hex digits of exactly 16 bytes', () => {
    expect(generationText(GEN)).toBe('00112233445566778899aabbccddeeff');
    expect(generationText(new Uint8Array(17))).toBeNull();
  });

  test('a summary is refused for a reader that reports an evaluation', () => {
    const r = openWriter(book(), 1);
    if (!r.ok) throw new Error(r.refusal);
    const real = readableRevision(r.writer.view() as WriterView);
    const as = (evaluations: number): ReadableWorkbook => ({
      ...real,
      facts: () => ({ ...real.facts(), evaluations }),
    });
    expect(workbookSummary(as(0), 1)).toBeInstanceOf(Uint8Array);
    expect(workbookSummary(as(1), 1)).toBeUndefined();
    r.writer.dispose();
  });

  test('refuses unusable limits or ports', () => {
    const f = fixture();
    expect(() =>
      createWriterHandlers({ maxInputBytes: 0, maxPageBytes: 4096 }, {} as never)
    ).toThrow(TypeError);
    expect(f.h.counters().opens).toBe(0);
  });
});
