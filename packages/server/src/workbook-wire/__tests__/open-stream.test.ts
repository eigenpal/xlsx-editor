/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The open replay stream: round trips, splits, a missing or cut terminal, cancellation, and each
// refusal. Synthetic bytes in memory only. No worker, no journal file, no calculation.
import { Buffer } from 'node:buffer';
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import { createOpenDecoder, decodeOpenStream } from '../open-decode.ts';
import { encodeOpenStream } from '../open-encode.ts';
import {
  OPEN_END_BYTES,
  OPEN_MAX_RECEIPT_WINDOW,
  OPEN_RECEIPT_WINDOW_AT,
  OPEN_TAGS,
} from '../open-frame.ts';
import type { OpenStreamRefusal } from '../open-types.ts';
import {
  LIMITS,
  baseItems,
  bytesOf,
  commandItem,
  compoundOf,
  concat,
  encodeAll,
  headOf,
  rawFrame,
  recordingSink,
  replayOf,
} from './open-doubles.ts';

/** A tiny valid stream: a 150-byte body in journal pieces of 100 and 50, and three commands. */
async function tinyStream() {
  const body = bytesOf(150, 3);
  const head = headOf(body.length);
  const items = [
    ...baseItems(body, 4, [100, 50]),
    commandItem(10, 5),
    commandItem(12, 5, 77, 'noop'),
    commandItem(13, 6),
  ];
  const { frames, outcome } = await encodeAll(head, replayOf(items).iterable);
  return { body, head, frames, outcome, bytes: concat(frames) };
}

const COMMANDS = [
  { sequence: 10, revision: 5, requestId: 10, text: 'op-10' },
  { sequence: 12, revision: 5, requestId: 77, text: 'noop' },
  { sequence: 13, revision: 6, requestId: 13, text: 'op-13' },
];

describe('round trip', () => {
  test('a tiny xlsx stream decodes to the same body, commands and totals', async () => {
    const { body, frames, outcome, bytes } = await tinyStream();
    // begin, 100 -> 64 + 36, 50, base-end, 3 commands, end.
    expect(frames.map((f) => f[0])).toEqual([1, 2, 2, 2, 3, 4, 4, 4, 5]);
    expect(frames.every((f) => f[0] !== OPEN_TAGS.base || f.length - 5 <= 64)).toBe(true);
    expect(outcome).toEqual({
      ok: true,
      bytes: bytes.length,
      frames: 8,
      commands: 3,
      lastSequence: 13,
      finalRevision: 6,
    });
    const { sink, record } = recordingSink();
    const result = await decodeOpenStream(bytes, { ...LIMITS, expectedRevision: 6 }, sink);
    expect(result).toMatchObject({
      ok: true,
      frames: 8,
      commands: 3,
      lastSequence: 13,
      finalRevision: 6,
    });
    expect(record.base).toHaveLength(1);
    expect(record.base[0].pkg).toEqual(body);
    expect(record.base[0].snapshot).toBeNull();
    expect(record.base[0].head).toMatchObject({
      checkpointRevision: 4,
      checkpointEndSequence: 9,
      bodyBytes: 150,
      bodyKind: 'xlsx',
    });
    expect(record.commands).toEqual(COMMANDS);
  });

  test('a compound body gives the snapshot and the package apart', async () => {
    const snapshot = bytesOf(40, 5);
    const pkg = bytesOf(90, 6);
    const body = compoundOf(snapshot, pkg);
    const head = headOf(body.length, { bodyKind: 'compound' });
    const { frames, outcome } = await encodeAll(head, replayOf(baseItems(body, 4, [64])).iterable);
    expect(outcome).toMatchObject({ ok: true, commands: 0, lastSequence: 9, finalRevision: 4 });
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(concat(frames), LIMITS, sink)).toMatchObject({ ok: true });
    expect(record.base[0].snapshot).toEqual(snapshot);
    expect(record.base[0].pkg).toEqual(pkg);
  });

  test('a compound snapshot length past the body is malformed', async () => {
    const body = compoundOf(bytesOf(10), bytesOf(10));
    new DataView(body.buffer).setUint32(4, 21);
    const head = headOf(body.length, { bodyKind: 'compound' });
    const { frames } = await encodeAll(head, replayOf(baseItems(body, 4, [64])).iterable);
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(concat(frames), LIMITS, sink)).toEqual({
      ok: false,
      reason: 'malformed',
    });
    expect(record.base).toHaveLength(0);
  });

  test('one byte at a time gives the same callbacks and result', async () => {
    const { bytes } = await tinyStream();
    const { sink, record } = recordingSink();
    const decoder = createOpenDecoder(LIMITS, sink);
    let last = null;
    for (let i = 0; i < bytes.length; i++) {
      last = await decoder.push(bytes.subarray(i, i + 1));
      if (i < bytes.length - 1) expect(last).toBeNull();
    }
    expect(last).toMatchObject({ ok: true, commands: 3 });
    expect(await decoder.finish()).toMatchObject({ ok: true, commands: 3 });
    expect(record.commands).toEqual(COMMANDS);
  });

  test('pushes that do not wait for each other run in order', async () => {
    const { bytes } = await tinyStream();
    const { sink, record } = recordingSink();
    const decoder = createOpenDecoder(LIMITS, sink);
    const pending = [];
    for (let at = 0; at < bytes.length; at += 7)
      pending.push(decoder.push(bytes.subarray(at, at + 7)));
    const results = await Promise.all(pending);
    expect(results.slice(0, -1).every((r) => r === null)).toBe(true);
    expect(results.at(-1)).toMatchObject({ ok: true });
    expect(record.commands).toEqual(COMMANDS);
  });

  test('the end frame keeps the generation of begin when a Buffer input changes', async () => {
    // A `Buffer` is a `Uint8Array` whose `slice` returns a view: the encoder takes its own copy.
    const generation = Buffer.from(headOf(150).generation);
    const replay = replayOf(baseItems(bytesOf(150), 4, [64]));
    const frames: Uint8Array[] = [];
    for await (const frame of encodeOpenStream(
      headOf(150, { generation }),
      replay.iterable,
      LIMITS
    )) {
      frames.push(frame);
      if (frame[0] === OPEN_TAGS.begin) generation.fill(0);
    }
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(concat(frames), LIMITS, sink)).toMatchObject({ ok: true });
    expect(record.base[0]?.head.generation).toEqual(headOf(150).generation);
  });
});

describe('a missing or cut terminal', () => {
  test('a stream without its end frame is truncated, after the callbacks ran', async () => {
    const { frames } = await tinyStream();
    const { sink, record } = recordingSink();
    const decoder = createOpenDecoder(LIMITS, sink);
    expect(await decoder.push(concat(frames.slice(0, -1)))).toBeNull();
    expect(await decoder.finish()).toEqual({ ok: false, reason: 'truncated' });
    // The worker saw everything except the end: it must publish nothing.
    expect(record.commands).toHaveLength(3);
  });

  test('a cut inside a frame is truncated, and the cut command never reaches the sink', async () => {
    const { bytes, frames } = await tinyStream();
    const cut = bytes.length - frames.at(-1)!.length - 1;
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(bytes.subarray(0, cut), LIMITS, sink)).toEqual({
      ok: false,
      reason: 'truncated',
    });
    expect(record.commands.map((c) => c.sequence)).toEqual([10, 12]);
  });

  test('a cut inside the body never reaches the sink', async () => {
    const { bytes } = await tinyStream();
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(bytes.subarray(0, 120), LIMITS, sink)).toEqual({
      ok: false,
      reason: 'truncated',
    });
    expect(record.base).toHaveLength(0);
  });

  test('a journal that gives a short body writes no base-end and no end', async () => {
    const body = bytesOf(150);
    const items = [...baseItems(body.subarray(0, 149), 4, [64]), commandItem(10, 5)];
    const { frames, outcome } = await encodeAll(headOf(150), replayOf(items).iterable);
    expect(outcome).toEqual({ ok: false, reason: 'truncated' });
    expect(frames.some((f) => f[0] === OPEN_TAGS.baseEnd || f[0] === OPEN_TAGS.end)).toBe(false);
  });

  test('a failed replay item stops the encoder without an end frame', async () => {
    const body = bytesOf(150);
    const items = [...baseItems(body, 4, [64]), commandItem(10, 5)];
    items.push({ kind: 'failed', reason: 'read' }, commandItem(11, 6));
    const replay = replayOf(items);
    const { frames, outcome } = await encodeAll(headOf(150), replay.iterable);
    expect(outcome).toEqual({ ok: false, reason: 'source-failed' });
    expect(frames.at(-1)![0]).toBe(OPEN_TAGS.command);
    expect(replay.state.closed).toBe(true);
  });

  test('bytes after the end frame are malformed, in the same push or a later one', async () => {
    const { bytes } = await tinyStream();
    const same = await decodeOpenStream(
      concat([bytes, new Uint8Array([1])]),
      LIMITS,
      recordingSink().sink
    );
    expect(same).toEqual({ ok: false, reason: 'malformed' });
    const decoder = createOpenDecoder(LIMITS, recordingSink().sink);
    expect(await decoder.push(bytes)).toMatchObject({ ok: true });
    expect(await decoder.push(new Uint8Array([0]))).toEqual({ ok: false, reason: 'malformed' });
    expect(await decoder.finish()).toEqual({ ok: false, reason: 'malformed' });
  });
});

describe('cancellation', () => {
  test('the encoder stops at the next item and closes the replay', async () => {
    const control = new AbortController();
    const body = bytesOf(150);
    const items = [...baseItems(body, 4, [64]), commandItem(10, 5), commandItem(11, 6)];
    const replay = replayOf(items);
    const frames: Uint8Array[] = [];
    const gen = encodeOpenStream(headOf(150), replay.iterable, LIMITS, control.signal);
    let step = await gen.next();
    while (step.done !== true) {
      frames.push(step.value);
      if (step.value[0] === OPEN_TAGS.command) control.abort();
      step = await gen.next();
    }
    expect(step.value).toEqual({ ok: false, reason: 'cancelled' });
    expect(frames.filter((f) => f[0] === OPEN_TAGS.command)).toHaveLength(1);
    expect(frames.some((f) => f[0] === OPEN_TAGS.end)).toBe(false);
    // Three base items and the first command: the second command is never pulled.
    expect(replay.state).toEqual({ pulled: 4, closed: true, finished: false });
  });

  test('an aborted signal refuses before begin and pulls nothing', async () => {
    const control = new AbortController();
    control.abort();
    const replay = replayOf(baseItems(bytesOf(150), 4, [64]));
    const out = await encodeAll(headOf(150), replay.iterable, LIMITS, control.signal);
    expect([out.outcome, out.frames.length, replay.state.pulled]).toEqual([
      { ok: false, reason: 'cancelled' },
      0,
      0,
    ]);
  });

  test('an abort at begin pulls nothing', async () => {
    const control = new AbortController();
    const replay = replayOf(baseItems(bytesOf(150), 4, [64]));
    const gen = encodeOpenStream(headOf(150), replay.iterable, LIMITS, control.signal);
    const first = await gen.next();
    expect(first.done !== true && first.value[0]).toBe(OPEN_TAGS.begin);
    control.abort();
    expect(await gen.next()).toEqual({ done: true, value: { ok: false, reason: 'cancelled' } });
    expect(replay.state.pulled).toBe(0);
  });

  for (const withCommands of [false, true]) {
    test(`an abort at base-end emits no later frame, ${withCommands ? 'with' : 'no'} commands`, async () => {
      const control = new AbortController();
      const base = baseItems(bytesOf(150), 4, [64]);
      const replay = replayOf([...base, ...(withCommands ? [commandItem(10, 5)] : [])]);
      const gen = encodeOpenStream(headOf(150), replay.iterable, LIMITS, control.signal);
      const tags: number[] = [];
      let step = await gen.next();
      while (step.done !== true) {
        tags.push(step.value[0]);
        if (step.value[0] === OPEN_TAGS.baseEnd) control.abort();
        step = await gen.next();
      }
      expect([tags, step.value]).toEqual([
        [OPEN_TAGS.begin, OPEN_TAGS.base, OPEN_TAGS.base, OPEN_TAGS.base, OPEN_TAGS.baseEnd],
        { ok: false, reason: 'cancelled' },
      ]);
      // The command that ends the base is pulled before base-end; nothing after it.
      expect(replay.state.pulled).toBe(base.length + (withCommands ? 1 : 0));
    });
  }

  test('the decoder refuses after an abort in a callback, with no later callback', async () => {
    const { bytes } = await tinyStream();
    const control = new AbortController();
    const { sink, record } = recordingSink({ onCommand: () => control.abort() });
    expect(await decodeOpenStream(bytes, LIMITS, sink, control.signal)).toEqual({
      ok: false,
      reason: 'cancelled',
    });
    expect(record.commands).toHaveLength(1);
  });

  test('the encoder stops between the split frames of one journal piece', async () => {
    const control = new AbortController();
    // One 150-byte piece becomes base frames of 64, 64 and 22 bytes.
    const replay = replayOf([
      { kind: 'base', revision: 4, bytes: bytesOf(150) },
      commandItem(10, 5),
    ]);
    const gen = encodeOpenStream(headOf(150), replay.iterable, LIMITS, control.signal);
    const frames: Uint8Array[] = [];
    let step = await gen.next();
    while (step.done !== true) {
      frames.push(step.value);
      if (step.value[0] === OPEN_TAGS.base) control.abort();
      step = await gen.next();
    }
    expect(step.value).toEqual({ ok: false, reason: 'cancelled' });
    expect(frames.map((f) => f[0])).toEqual([OPEN_TAGS.begin, OPEN_TAGS.base]);
    expect(replay.state.pulled).toBe(1);
    expect(replay.state.closed).toBe(true);
  });

  test('an abort in the base callback stops the same push before any command', async () => {
    const { bytes } = await tinyStream();
    const control = new AbortController();
    const { sink, record } = recordingSink({ onBase: () => control.abort() });
    const decoder = createOpenDecoder(LIMITS, sink, control.signal);
    expect(await decoder.push(bytes)).toEqual({ ok: false, reason: 'cancelled' });
    expect(await decoder.finish()).toEqual({ ok: false, reason: 'cancelled' });
    expect(record.base).toHaveLength(1);
    expect(record.commands).toHaveLength(0);
  });

  test('an aborted signal refuses the first push and the finish', async () => {
    const { bytes } = await tinyStream();
    const control = new AbortController();
    control.abort();
    const { sink, record } = recordingSink();
    const decoder = createOpenDecoder(LIMITS, sink, control.signal);
    expect(await decoder.push(bytes)).toEqual({ ok: false, reason: 'cancelled' });
    expect(await decoder.finish()).toEqual({ ok: false, reason: 'cancelled' });
    expect(record.base).toHaveLength(0);
  });

  test('an abort before finish is cancelled, not truncated', async () => {
    const { bytes } = await tinyStream();
    const control = new AbortController();
    const decoder = createOpenDecoder(LIMITS, recordingSink().sink, control.signal);
    expect(await decoder.push(bytes.subarray(0, 10))).toBeNull();
    control.abort();
    expect(await decoder.finish()).toEqual({ ok: false, reason: 'cancelled' });
  });
});

describe('refusals', () => {
  test('a changed body byte is a digest refusal before the base callback', async () => {
    const { bytes } = await tinyStream();
    const bad = bytes.slice();
    bad[5 + 49 + 5 + 3] ^= 1; // The fourth byte of the first base frame body.
    const { sink, record } = recordingSink();
    expect(await decodeOpenStream(bad, LIMITS, sink)).toEqual({ ok: false, reason: 'digest' });
    expect(record.base).toHaveLength(0);
  });

  test('an end frame that does not match the stream is an identity refusal', async () => {
    const { bytes } = await tinyStream();
    const end = bytes.length - OPEN_END_BYTES;
    expect(OPEN_END_BYTES).toBe(48);
    for (const at of [0, 16 + 7, 24 + 7, 32 + 7, 40 + 7]) {
      const bad = bytes.slice();
      bad[end + at] ^= 1;
      expect(await decodeOpenStream(bad, LIMITS, recordingSink().sink)).toEqual({
        ok: false,
        reason: 'identity',
      });
    }
  });

  test('a final revision that differs from the expected one is refused', async () => {
    const { bytes } = await tinyStream();
    const limits = { ...LIMITS, expectedRevision: 7 };
    expect(await decodeOpenStream(bytes, limits, recordingSink().sink)).toEqual({
      ok: false,
      reason: 'revision',
    });
  });

  test('the sink refuses the base, or refuses or throws at a command', async () => {
    const { bytes } = await tinyStream();
    const base = recordingSink({ refuseBase: true });
    expect(await decodeOpenStream(bytes, LIMITS, base.sink)).toEqual({
      ok: false,
      reason: 'sink-refused',
    });
    expect(base.record.commands).toHaveLength(0);
    for (const options of [{ refuseSequence: 12 }, { throwSequence: 12 }]) {
      const { sink, record } = recordingSink(options);
      expect(await decodeOpenStream(bytes, LIMITS, sink)).toEqual({
        ok: false,
        reason: 'sink-refused',
      });
      expect(record.commands.every((c) => c.sequence <= 12)).toBe(true);
    }
  });

  test('the encoder refuses order and revision faults in the replay', async () => {
    const body = bytesOf(100);
    const base = baseItems(body, 4, [64]);
    const cases: [ReturnType<typeof commandItem>[], OpenStreamRefusal][] = [
      [[commandItem(10, 5), commandItem(10, 6)], 'order'],
      [[commandItem(9, 5)], 'order'],
      [[commandItem(10, 6)], 'revision'],
      [[commandItem(10, 3)], 'revision'],
      [[commandItem(10, 5, 0)], 'malformed'],
      [[commandItem(10, 5, 1, 'x'.repeat(129))], 'too-large'],
    ];
    for (const [commands, reason] of cases) {
      const { outcome } = await encodeAll(headOf(100), replayOf([...base, ...commands]).iterable);
      expect(outcome).toEqual({ ok: false, reason });
    }
    const late = [...base, commandItem(10, 5), base[0]];
    expect((await encodeAll(headOf(100), replayOf(late).iterable)).outcome).toEqual({
      ok: false,
      reason: 'order',
    });
    const wrongRevision = baseItems(body, 3, [64]);
    expect((await encodeAll(headOf(100), replayOf(wrongRevision).iterable)).outcome).toEqual({
      ok: false,
      reason: 'revision',
    });
    const long = baseItems(bytesOf(101), 4, [64]);
    expect((await encodeAll(headOf(100), replayOf(long).iterable)).outcome).toEqual({
      ok: false,
      reason: 'malformed',
    });
  });

  test('the decoder refuses frames out of place and unknown tags', async () => {
    const { frames } = await tinyStream();
    const [begin, b1, b2, b3, baseEnd, c1, , , end] = frames;
    const cases: [Uint8Array[], OpenStreamRefusal][] = [
      [[b1], 'order'],
      [[begin, begin], 'order'],
      [[begin, c1], 'order'],
      [[begin, b1, b2, b3, end], 'order'],
      [[begin, b1, baseEnd], 'truncated'],
      [[begin, b1, b2, b3, baseEnd, b1], 'order'],
      [[rawFrame(9, new Uint8Array(1))], 'malformed'],
      [[rawFrame(OPEN_TAGS.begin, new Uint8Array(48))], 'malformed'],
      [[begin, b1, b2, b3, baseEnd, rawFrame(OPEN_TAGS.command, new Uint8Array(23))], 'malformed'],
      [[begin, rawFrame(OPEN_TAGS.base, new Uint8Array(0))], 'malformed'],
      [[begin, rawFrame(OPEN_TAGS.base, new Uint8Array(65))], 'too-large'],
    ];
    for (const [parts, reason] of cases) {
      const { sink, record } = recordingSink();
      expect(await decodeOpenStream(concat(parts), LIMITS, sink)).toEqual({
        ok: false,
        reason,
      });
      expect(record.commands).toHaveLength(0);
    }
  });

  test('a decoded command must step the revision by 0 or 1 and raise the sequence', async () => {
    const { frames } = await tinyStream();
    const prefix = frames.slice(0, 5);
    const command = (sequence: number, revision: number, requestId = 1) => {
      const body = new Uint8Array(24);
      const view = new DataView(body.buffer);
      view.setUint32(4, sequence);
      view.setUint32(12, revision);
      view.setUint32(20, requestId);
      return rawFrame(OPEN_TAGS.command, body);
    };
    const cases: [Uint8Array[], OpenStreamRefusal][] = [
      [[command(9, 4)], 'order'],
      [[command(10, 6)], 'revision'],
      [[command(10, 3)], 'revision'],
      [[command(10, 4, 0)], 'malformed'],
    ];
    for (const [parts, reason] of cases) {
      expect(
        await decodeOpenStream(concat([...prefix, ...parts]), LIMITS, recordingSink().sink)
      ).toEqual({ ok: false, reason });
    }
  });

  test('a begin frame with a bad kind, reserved byte or empty body is malformed', async () => {
    const { frames } = await tinyStream();
    const at = 5;
    // Byte 40 is the kind; bytes 43 to 48 are reserved after the receipt window (41 and 42).
    for (const [offset, value] of [
      [40, 3],
      [43, 1],
      [48, 1],
    ] as const) {
      const bad = frames[0].slice();
      bad[at + offset] = value;
      expect(await decodeOpenStream(bad, LIMITS, recordingSink().sink)).toEqual({
        ok: false,
        reason: 'malformed',
      });
    }
    const empty = frames[0].slice();
    new DataView(empty.buffer).setUint32(at + 36, 0);
    expect(await decodeOpenStream(empty, LIMITS, recordingSink().sink)).toEqual({
      ok: false,
      reason: 'malformed',
    });
  });

  test('a begin frame states the receipt window of the journal, within its bound', async () => {
    const { frames } = await tinyStream();
    const at = 5;
    const withWindow = (n: number) => {
      const f = frames[0].slice();
      new DataView(f.buffer).setUint16(at + OPEN_RECEIPT_WINDOW_AT, n);
      return concat([f, ...frames.slice(1)]);
    };
    // 0 states no window: the head has none. A writer refuses such a head.
    const none = recordingSink();
    expect(await decodeOpenStream(withWindow(0), LIMITS, none.sink)).toMatchObject({ ok: true });
    expect('receiptWindow' in none.record.base[0].head).toBe(false);
    for (const n of [1, 8, OPEN_MAX_RECEIPT_WINDOW]) {
      const { sink, record } = recordingSink();
      expect(await decodeOpenStream(withWindow(n), LIMITS, sink)).toMatchObject({ ok: true });
      expect(record.base[0].head.receiptWindow).toBe(n);
    }
    for (const n of [OPEN_MAX_RECEIPT_WINDOW + 1, 0xffff])
      expect(await decodeOpenStream(withWindow(n), LIMITS, recordingSink().sink)).toEqual({
        ok: false,
        reason: 'malformed',
      });
    // The encoder writes the window of the head, and refuses one past the bound or not whole.
    const head = headOf(10);
    const one = await encodeAll(
      { ...head, receiptWindow: 8 },
      replayOf(baseItems(bytesOf(10), 4, [10])).iterable
    );
    expect(one.outcome).toMatchObject({ ok: true });
    expect(new DataView(one.frames[0].buffer).getUint16(at + OPEN_RECEIPT_WINDOW_AT)).toBe(8);
    expect(one.frames[0].length).toBe(frames[0].length);
    for (const receiptWindow of [0, OPEN_MAX_RECEIPT_WINDOW + 1, 1.5]) {
      const bad = await encodeAll(
        { ...head, receiptWindow },
        replayOf(baseItems(bytesOf(10), 4, [10])).iterable
      );
      expect(bad.outcome).toMatchObject({ ok: false });
    }
  });

  test('invalid limits refuse at once on both sides', async () => {
    const bad = { ...LIMITS, maxChunkBytes: 0 };
    const replay = replayOf([]);
    expect((await encodeAll(headOf(10), replay.iterable, bad)).outcome).toEqual({
      ok: false,
      reason: 'limits',
    });
    expect(replay.state.pulled).toBe(0);
    const decoder = createOpenDecoder({ ...LIMITS, maxStreamBytes: 1.5 }, recordingSink().sink);
    expect(await decoder.push(new Uint8Array(1))).toEqual({ ok: false, reason: 'limits' });
    const expected = createOpenDecoder({ ...LIMITS, expectedRevision: -1 }, recordingSink().sink);
    expect(await expected.finish()).toEqual({ ok: false, reason: 'limits' });
  });

  test('the digest in the base-end frame is the SHA-256 of the whole body', async () => {
    const { frames, body } = await tinyStream();
    const baseEnd = frames.find((f) => f[0] === OPEN_TAGS.baseEnd)!;
    expect(baseEnd.subarray(5)).toEqual(new Uint8Array(createHash('sha256').update(body).digest()));
  });
});
