// Byte bounds of pending input, the settlement of each input (its ticket) through the ports,
// disposal of every pending ticket, and cancellation of an input at each step of its life.

import { describe, expect, test } from 'bun:test';
import {
  MAX_COMMAND_BYTES,
  MAX_PENDING_BYTES,
  MAX_PENDING_INPUTS,
  RECEIPT_WAIT_MS,
} from '../controller.ts';
import { estimateCommandBytes, InputBook, MAX_COMMAND_OPS } from '../inputs.ts';
import type { ConnectionCommand } from '../types.ts';
import { edit, GEN, opened, receipt, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };
const KIB = 1024;

function online(options: Parameters<typeof setup>[0] = {}) {
  const h = setup(options);
  h.c.setView('Items', VIEW);
  h.c.connect();
  h.c.receive(opened(5));
  return h;
}

const refuse = (code: string, requestId = 1, revision = 5) =>
  ({ kind: 'refused', generation: GEN, requestId, code, revision }) as const;

const text = (n: number): Extract<ConnectionCommand, { kind: 'edit' }> => ({
  kind: 'edit',
  ops: [
    {
      op: 'setCellValue',
      sheet: 'Items',
      ref: 'B2',
      value: { type: 'string', value: 'x'.repeat(n) },
    },
  ],
  selectionBefore: null,
  selectionAfter: null,
});

describe('byte bounds', () => {
  test('a command over 256 KiB is refused before anything is kept or sent', () => {
    const h = online({ sizeOf: () => MAX_COMMAND_BYTES + 1 });
    expect(h.c.submit(edit('B2', 1))).toEqual({ ok: false, code: 'command-too-large' });
    expect(h.c.status()).toMatchObject({ pending: 0, pendingBytes: 0 });
    expect(h.of('command').length).toBe(0);
    expect(h.settled).toEqual([]);
  });

  test('a command of 1,024 ops is sent, and one of 1,025 is refused before the send', () => {
    const many = (n: number): ConnectionCommand => {
      const one = text(1);
      return { ...one, ops: Array.from({ length: n }, () => one.ops[0]!) };
    };
    const h = online();
    expect(h.c.submit(many(MAX_COMMAND_OPS + 1))).toEqual({ ok: false, code: 'command-too-large' });
    expect(h.c.status()).toMatchObject({ pending: 0, pendingBytes: 0 });
    expect(h.of('command').length).toBe(0);
    expect(h.c.submit(many(MAX_COMMAND_OPS)).ok).toBe(true);
    expect(h.of('command').length).toBe(1);
  });

  test('a size that is not a finite number is refused as too large', () => {
    for (const n of [Number.NaN, Number.POSITIVE_INFINITY]) {
      const h = online({ sizeOf: () => n });
      expect(h.c.submit(edit('B2', 1))).toEqual({ ok: false, code: 'command-too-large' });
    }
  });

  test('intake pauses before 512 KiB of pending input, and a receipt frees the bytes', () => {
    const h = online({ sizeOf: () => 200 * KIB });
    expect(h.c.submit(edit('B2', 1)).ok).toBe(true);
    expect(h.c.submit(edit('B3', 2)).ok).toBe(true);
    expect(h.c.submit(edit('B4', 3))).toEqual({ ok: false, code: 'queue-full' });
    expect(h.c.status()).toMatchObject({ pending: 2, pendingBytes: 400 * KIB });
    h.c.receive(receipt(1, 5));
    expect(h.c.status()).toMatchObject({ pending: 1, pendingBytes: 200 * KIB });
    expect(h.c.submit(edit('B4', 3)).ok).toBe(true);
    expect(h.c.status().pendingBytes).toBeLessThanOrEqual(MAX_PENDING_BYTES);
  });

  test('the estimate is an upper bound of UTF-8 bytes, and its walk stops at the cap', () => {
    const wide = text(1000);
    const utf8 = new TextEncoder().encode(JSON.stringify(wide)).length;
    expect(estimateCommandBytes(wide)).toBeGreaterThanOrEqual(utf8);
    const astral = text(0);
    const bigText: ConnectionCommand = {
      ...astral,
      ops: [
        {
          op: 'setCellValue',
          sheet: astral.ops[0]!.sheet,
          ref: astral.ops[0]!.ref,
          value: { type: 'string', value: '\u{1F600}'.repeat(500) },
        },
      ],
    };
    const encoded = new TextEncoder().encode(JSON.stringify(bigText)).length;
    expect(estimateCommandBytes(bigText)).toBeGreaterThanOrEqual(encoded);
    // Many ops: the walk returns once past the cap, so its cost does not follow the op count.
    const one = edit('B2', 1);
    const many: ConnectionCommand = {
      ...one,
      ops: Array.from({ length: 200_000 }, () => one.ops[0]!),
    };
    const cap = 4 * KIB;
    const n = estimateCommandBytes(many, cap);
    expect(n).toBeGreaterThan(cap);
    expect(n).toBeLessThan(cap + 256);
    expect(online().c.submit(text(MAX_COMMAND_BYTES))).toEqual({
      ok: false,
      code: 'command-too-large',
    });
  });

  test('the book never holds more than eight inputs or 512 KiB, whatever the order of calls', () => {
    const book = new InputBook();
    let seed = 7;
    const rand = () => (seed = (seed * 1_103_515_245 + 12_345) % 2 ** 31) / 2 ** 31;
    for (let i = 0; i < 2_000; i += 1) {
      const r = rand();
      if (r < 0.5) book.admit(edit('B2', i), Math.floor(rand() * 300 * KIB));
      else if (r < 0.65)
        book.fly((input) => ({
          kind: 'command',
          generation: GEN,
          requestId: 1,
          baseRevision: 0,
          command: input.command,
        }));
      else if (r < 0.75) book.settleInFlight('confirmed');
      else if (r < 0.8) book.land();
      else if (r < 0.9) book.cancel(1 + Math.floor(rand() * i));
      else book.settleInFlight('kept', 'store-refused');
      expect(book.waiting).toBeLessThanOrEqual(MAX_PENDING_INPUTS);
      expect(book.bytes).toBeLessThanOrEqual(MAX_PENDING_BYTES);
      expect(book.bytes).toBeGreaterThanOrEqual(0);
    }
    book.dispose();
    expect(book.bytes).toBe(0);
  });
});

describe('tickets', () => {
  test('each input settles once through the port, in order, before the status', () => {
    const order: string[] = [];
    const h = online();
    h.c.subscribe(() => order.push('listener'));
    const a = h.c.submit(edit('B2', 1));
    const b = h.c.submit(edit('B3', 2));
    h.c.receive(receipt(1, 5));
    h.c.receive(receipt(2, 6, false, 'no-op'));
    h.c.receive(receipt(2, 6, true, 'no-op'));
    expect(h.settled).toEqual([
      {
        inputId: a.ok ? a.inputId : -1,
        command: edit('B2', 1),
        outcome: 'confirmed',
        reason: null,
        cancelRequested: false,
        baseRevision: 5,
        revision: 6,
      },
      {
        inputId: b.ok ? b.inputId : -1,
        command: edit('B3', 2),
        outcome: 'no-op',
        reason: null,
        cancelRequested: false,
        baseRevision: 6,
        revision: 6,
      },
    ]);
    expect(Object.isFrozen(h.settled[0])).toBe(true);
    expect(h.statuses.at(-1)).toMatchObject({ pending: 0, pendingBytes: 0, revision: 6 });
  });

  test('dispose settles every pending ticket `disposed` once, clears timers and sends no more', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    h.c.submit(edit('B3', 2));
    h.c.submit(edit('B4', 3));
    h.c.receive(refuse('store-refused'));
    h.c.submit(edit('B5', 4));
    expect(h.c.unconfirmed().length).toBe(1);
    expect(h.scheduler.timers.size).toBe(1);
    h.c.dispose();
    const disposed = h.settled.filter((s) => s.outcome === 'disposed').map((s) => s.inputId);
    expect(disposed).toEqual([2, 3, 4]);
    expect(h.c.unconfirmed()).toEqual([]);
    expect(h.c.pending()).toEqual([]);
    expect(h.scheduler.timers.size).toBe(0);
    const sent = h.sent.length;
    const settled = h.settled.length;
    h.c.dispose();
    h.c.receive(receipt(2, 5));
    h.c.channelDown();
    h.c.channelUp();
    h.c.resync();
    h.c.setView('Items', VIEW);
    h.c.resumeViews();
    h.scheduler.advance(RECEIPT_WAIT_MS * 64);
    expect(h.sent.length).toBe(sent);
    expect(h.settled.length).toBe(settled);
    expect(new Set(h.settled.map((s) => s.inputId)).size).toBe(h.settled.length);
  });

  test('dispose while offline settles the waiting tickets and sends nothing', () => {
    const h = online();
    h.c.channelDown();
    h.c.submit(edit('B2', 1));
    const sent = h.sent.length;
    h.c.dispose();
    expect(h.sent.length).toBe(sent);
    expect(h.settled.map((s) => s.outcome)).toEqual(['disposed']);
  });

  test('a port may call the controller again; the nested calls finish in the outer loop', () => {
    const h = online();
    let again = true;
    const seen: number[] = [];
    h.c.subscribe(() => {
      seen.push(h.c.status().pending);
      if (again && h.c.status().pending === 0) {
        again = false;
        h.c.submit(edit('B9', 9));
      }
    });
    h.c.submit(edit('B2', 1));
    h.c.receive(receipt(1, 5));
    expect(h.lastCommand()).toMatchObject({ requestId: 2, baseRevision: 6 });
    expect(h.c.status().pending).toBe(1);
  });
});

describe('cancellation', () => {
  test('a cancel of an input in flight marks it; its receipt confirms it, marked', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    expect(a.ok && h.c.cancel(a.inputId)).toBe(false);
    expect(h.c.pending()[0]).toMatchObject({ state: 'in-flight', cancelRequested: true });
    h.scheduler.advance(RECEIPT_WAIT_MS);
    // The retry is the identical message: a cancel never changes what a request id carries.
    expect(h.of('command')).toEqual([h.of('command')[0]!, h.of('command')[0]!]);
    h.c.receive(receipt(1, 5, true));
    expect(h.settled).toMatchObject([{ outcome: 'confirmed', cancelRequested: true }]);
  });

  test('an input that was not applied settles with no revisions', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    h.c.submit(edit('B3', 2));
    h.c.receive(refuse('store-refused'));
    h.c.dispose();
    for (const s of h.settled) expect([s.baseRevision, s.revision]).toEqual([null, null]);
    expect(h.settled.map((s) => s.outcome)).toEqual(['kept', 'disposed']);
  });

  test('a definite refusal of a cancelled input settles it `cancelled`, not kept', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    if (a.ok) h.c.cancel(a.inputId);
    h.c.receive(refuse('store-refused'));
    expect(h.settled).toMatchObject([{ outcome: 'cancelled', reason: 'store-refused' }]);
    expect(h.c.unconfirmed()).toEqual([]);
  });

  test('busy on the only copy settles a cancelled input; the request id goes to the next input', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    h.c.submit(edit('B3', 2));
    if (a.ok) h.c.cancel(a.inputId);
    h.c.receive(refuse('busy'));
    expect(h.settled).toMatchObject([{ outcome: 'cancelled', reason: null }]);
    expect(h.lastCommand()).toMatchObject({ requestId: 1, baseRevision: 5 });
    expect(h.lastCommand().command).toEqual(edit('B3', 2));
  });

  test('busy after a retry keeps the cancelled input in flight: an earlier copy can still apply', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    h.scheduler.advance(RECEIPT_WAIT_MS);
    if (a.ok) h.c.cancel(a.inputId);
    h.c.receive(refuse('busy'));
    expect(h.settled).toEqual([]);
    h.scheduler.advance(RECEIPT_WAIT_MS);
    const commands = h.of('command');
    expect(commands.length).toBe(3);
    for (const m of commands) expect(m).toBe(commands[0]!);
    h.c.receive(receipt(1, 5, true));
    expect(h.settled).toMatchObject([{ outcome: 'confirmed', cancelRequested: true }]);
  });

  test('a refusal after more copies fences the request id with a hello; late replies attach to nothing', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    h.c.submit(edit('B3', 2));
    h.scheduler.advance(RECEIPT_WAIT_MS);
    h.c.receive(refuse('store-refused'));
    // Another copy of request 1 waits for its reply: the next input does not take the id yet.
    expect(h.of('command').length).toBe(2);
    expect(h.sent.at(-1)).toEqual({
      kind: 'hello',
      textConversion: true,
      generation: GEN,
      lastRequestId: 0,
    });
    h.c.receive(refuse('store-refused'));
    expect(h.c.unconfirmed().map((i) => i.inputId)).toEqual([1]);
    h.c.receive(opened(5, 0));
    expect(h.lastCommand()).toMatchObject({ requestId: 1, command: edit('B3', 2) });
    expect(h.settled.length).toBe(1);
  });

  test('after a reconnect a cancelled request that was not recorded goes again, identical', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    const first = h.lastCommand();
    if (a.ok) h.c.cancel(a.inputId);
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(opened(5, 0));
    expect(h.lastCommand()).toBe(first);
    h.c.receive(refuse('busy'));
    // Two copies went: busy cannot settle it, the same message goes again.
    expect(h.settled).toEqual([]);
  });

  test('an unknown outcome keeps a cancelled input for correction', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 1));
    if (a.ok) h.c.cancel(a.inputId);
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(opened(9, 4, [{ requestId: 4, baseRevision: 8 }]));
    expect(h.settled).toMatchObject([
      { outcome: 'kept', reason: 'request-expired', cancelRequested: true },
    ]);
    expect(h.c.unconfirmed().length).toBe(1);
  });

  test('a cancel of a queued input settles it now; of a kept input removes it', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    const b = h.c.submit(edit('B3', 2));
    expect(b.ok && h.c.cancel(b.inputId)).toBe(true);
    expect(h.settled).toMatchObject([{ inputId: 2, outcome: 'cancelled' }]);
    h.c.receive(refuse('store-refused'));
    expect(h.c.cancel(1)).toBe(true);
    expect(h.c.unconfirmed()).toEqual([]);
    expect(h.c.cancel(1)).toBe(false);
    expect(h.settled.length).toBe(2);
  });
});
