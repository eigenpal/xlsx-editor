/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lifetime of a writer session (server task 2.3) when handler calls overlap. Each open and
// each teardown starts a new epoch: a delayed open never publishes over a newer open or a closed
// worker, and a view, a write or a confirm binds to the session that is current when it starts.
// The first confirm after a checkpoint must pass the checkpoint end sequence. The journal, the
// writer and the codecs are real; the bodies are small synthetic frames, and a gate fixes the
// order of each race.
import { describe, expect, test } from 'bun:test';
import { replayBody } from '../../supervisor/replay-body';
import type { WorkbookHandlerContext } from '../../supervisor/capsule';
import {
  CONFIRM_REPLY_BYTES,
  WRITE_REPLY_MAX_BYTES,
  decodeConfirmReply,
  decodeWriteReply,
  encodeConfirmBody,
} from '../../workbook-wire/write';
import { commandProcessor } from '../../workbook-command/worker';
import { encodeViewQuery, type ViewQuery } from '../../workbook/protocol';
import { decodeViewPage } from '../../workbook/view-page';
import { openWriter } from '../writer';
import { GEN_HEX, Supervisor, type WriteStep, book, concat, setA1 } from './harness';

const ctx = (frames: Uint8Array[], revision = 1, limitBytes = 4096): WorkbookHandlerContext => ({
  revision,
  body: replayBody('job', new Uint8Array(28), frames),
  signal: new AbortController().signal,
  limitBytes,
});

/** `context` with a body whose first read waits for `release`. */
function gated(context: WorkbookHandlerContext) {
  let release!: () => void;
  const gate = new Promise<void>((r) => {
    release = r;
  });
  const body = context.body;
  const delayed: WorkbookHandlerContext = {
    ...context,
    body: {
      channel: body.channel,
      metadata: body.metadata,
      declaredMaxBytes: body.declaredMaxBytes,
      next: async () => {
        await gate;
        return body.next();
      },
      discard: () => body.discard(),
    },
  };
  return { context: delayed, release };
}

/** The stored value of A1 at `revision`. */
const a1 = async (s: Supervisor, revision: number) =>
  ((await s.cells(revision)) as unknown[][])[0]?.[2];
const number = (value: number) => ({ kind: 'number', value });
/** The kind of a confirm reply, or undefined for a fault or no confirm. */
const confirmed = async (step: Promise<WriteStep>) => {
  const reply = (await step).confirm;
  return reply !== undefined && 'kind' in reply ? reply.kind : undefined;
};

async function started(): Promise<Supervisor> {
  const s = await Supervisor.create();
  expect((await s.boot()).summary?.revision).toBe(1);
  return s;
}

describe('an open that loses its epoch publishes nothing', () => {
  test('a teardown during the open leaves no session', async () => {
    const s = await started();
    const h = s.worker!;
    const refusals = h.counters().openRefusals;
    const pending = h.open(ctx(await s.frames()));
    h.close();
    expect((await pending).ok).toBe(false);
    expect(h.counters().openRefusals).toBe(refusals + 1);
    expect((await s.view(1))?.ok).toBe(false);
  });

  test('a failed replacing open leaves no session from the earlier open', async () => {
    const s = await started();
    const h = s.worker!;
    const first = h.open(ctx(await s.frames()));
    expect((await h.open(ctx([new Uint8Array(1)]))).ok).toBe(false);
    expect((await first).ok).toBe(false);
    expect((await s.view(1))?.ok).toBe(false);
  });

  test('a delayed open never replaces a newer one, and the newer one keeps working', async () => {
    const s = await started();
    const initial = await s.frames();
    expect(await confirmed(s.write(setA1(1, 1, 5)))).toBe('confirmed');
    const h = s.worker!;
    const old = gated(ctx(initial, 1));
    const first = h.open(old.context);
    expect((await h.open(ctx(await s.frames(), 2))).ok).toBe(true);
    old.release();
    expect((await first).ok).toBe(false);
    expect(await a1(s, 2)).toEqual(number(5));
    // The newer session still prepares and confirms the next request.
    expect(await confirmed(s.write(setA1(2, 2, 9)))).toBe('confirmed');
    expect(await a1(s, 3)).toEqual(number(9));
  });

  test('the control: a teardown after a complete open drops the session', async () => {
    const s = await started();
    expect((await s.worker!.open(ctx(await s.frames()))).ok).toBe(true);
    expect((await s.view(1))?.ok).toBe(true);
    s.worker!.close();
    expect((await s.view(1))?.ok).toBe(false);
  });
});

describe('a write or a confirm binds to the session that is current when it starts', () => {
  test('a late confirm refuses and leaves the replacing session in place', async () => {
    const s = await started();
    const pending = await s.prepare(setA1(1, 1, 7));
    if (pending.kind !== 'prepared') throw new Error(pending.kind);
    const durable = await s.journalCommit(pending);
    if (durable.kind !== 'durable') throw new Error(durable.kind);
    const h = s.worker!;
    const body = encodeConfirmBody({ requestId: 1, sequence: durable.sequence }) as Uint8Array;
    const late = gated(ctx([body], 2, CONFIRM_REPLY_BYTES));
    const confirm = h.confirm(late.context);
    expect((await h.open(ctx(await s.frames(), 2))).ok).toBe(true);
    const disposals = h.counters().disposals;
    late.release();
    const reply = await confirm;
    expect(reply.ok && decodeConfirmReply(reply.bytes)).toMatchObject({
      kind: 'refused',
      code: 'disposed',
      revision: 2,
    });
    expect(h.counters().disposals).toBe(disposals);
    s.revision = 2;
    expect(await a1(s, 2)).toEqual(number(7));
  });

  test('a late write refuses and the replacing session takes the retry', async () => {
    const s = await started();
    const h = s.worker!;
    const edit = (cmd: Uint8Array, revision: number): WorkbookHandlerContext => ({
      revision,
      body: replayBody('edit', new Uint8Array(28), [cmd]),
      signal: new AbortController().signal,
      limitBytes: WRITE_REPLY_MAX_BYTES,
    });
    const late = gated(edit(setA1(1, 1, 3), 1));
    const write = h.write(late.context);
    expect((await h.open(ctx(await s.frames(), 1))).ok).toBe(true);
    late.release();
    expect(await write).toEqual({ ok: false, reason: 'invalid' });
    expect(h.counters()).toMatchObject({ prepared: 0, writeFaults: 1, disposals: 0 });
    // Nothing is held in the newer session: the retry of the same request prepares there.
    expect(await confirmed(s.write(setA1(1, 1, 3)))).toBe('confirmed');
    expect(await a1(s, 2)).toEqual(number(3));
    // The control: the same context, not raced, prepares.
    const next = await h.write(edit(setA1(2, 2, 4), 2));
    expect(next.ok && decodeWriteReply(next.bytes).kind).toBe('prepared');
  });
});

describe('a view binds to the session that is current when it starts', () => {
  const query: ViewQuery = {
    area: { r0: 0, c0: 0, r1: 1, c1: 1 },
    sheet: 0,
    revision: 1,
    generation: 0,
    maxCells: 4,
    after: null,
  };
  /** A view whose query read waits; `race` runs before the read ends. */
  async function delayedView(race: (s: Supervisor) => Promise<void>) {
    const s = await started();
    const h = s.worker!;
    const late = gated(ctx([encodeViewQuery(query) as Uint8Array]));
    const view = h.view(late.context);
    await race(s);
    late.release();
    const reply = await view;
    return { s, page: reply.ok ? decodeViewPage(reply.bytes, query) : undefined };
  }

  test('a view started before a replacing open at the same revision gives no page', async () => {
    const { s, page } = await delayedView(async (s) => {
      s.worker!.close();
      expect((await s.worker!.open(ctx(await s.frames()))).ok).toBe(true);
    });
    expect(page).toEqual({ ok: false, refusal: 'no-workbook', revision: 1 });
    // The replacing session serves a view that starts after it.
    expect((await s.view(1))?.ok).toBe(true);
  });

  test('a view started before a teardown gives no page', async () => {
    const { page } = await delayedView(async (s) => s.worker!.close());
    expect(page).toEqual({ ok: false, refusal: 'no-workbook', revision: 1 });
  });

  test('the control: a delayed view of the same session gives its page', async () => {
    const { page } = await delayedView(async () => {});
    expect(page).toMatchObject({ ok: true, revision: 1 });
  });
});

describe('the first confirm after a checkpoint', () => {
  for (const fresh of [true, false])
    test(`a confirm ${fresh ? 'past' : 'at'} the checkpoint end sequence is ${fresh ? 'confirmed' : 'refused'}`, async () => {
      const s = await started();
      expect((await s.write(setA1(1, 1, 1))).reply.kind).toBe('prepared');
      // A checkpoint of revision 1 with the window of the no-op, and no command after it.
      const opened = openWriter(book(), 1);
      if (!opened.ok) throw new Error(opened.refusal);
      const writer = opened.writer;
      const p = commandProcessor(writer, GEN_HEX)!;
      for await (const item of s.journal.replay())
        if (item.kind === 'command') expect(await p.replay(item.payload, item)).toBe(true);
      const snapshot = p.snapshot()!;
      const prefix = new Uint8Array(8);
      new DataView(prefix.buffer).setUint32(4, snapshot.byteLength);
      const data = concat([prefix, snapshot, writer.checkpoint()!.bytes]);
      const made = await s.journal.checkpoint({
        revision: 1,
        declaredBytes: data.length,
        bytes: {
          async *[Symbol.asyncIterator]() {
            for (let i = 0; i < data.length; i += 1000) yield data.subarray(i, i + 1000);
          },
        },
      });
      expect(made.kind).toBe('durable');
      expect((await s.journal.promote(null, s.verifier())).kind).toBe('durable');
      s.bodyKind = 'compound';
      await s.crash();
      expect((await s.boot()).summary?.revision).toBe(1);
      const floor = s.journal.state.base.endSequence;
      expect(floor).toBeGreaterThan(0);
      const next = await s.prepare(setA1(2, 1, 6));
      if (next.kind !== 'prepared') throw new Error(next.kind);
      const durable = await s.journalCommit(next);
      if (durable.kind !== 'durable') throw new Error(durable.kind);
      expect(durable.sequence).toBeGreaterThan(floor);
      const answer = await s.confirm(2, fresh ? durable.sequence : floor, 2);
      expect(answer.reply).toMatchObject(
        fresh
          ? { kind: 'confirmed', sequence: durable.sequence }
          : { kind: 'refused', code: 'sequence' }
      );
    });
});
