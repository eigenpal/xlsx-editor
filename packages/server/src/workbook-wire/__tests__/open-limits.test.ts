/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The open replay stream at its limits: u53 fields at the safe-integer edge, a body and a stream
// that exactly fill their limits or pass them by one byte, frame-at-a-time streaming, and a replay
// from an in-memory durable journal. Synthetic bytes in memory only.
import { describe, expect, test } from 'bun:test';
import { createJournal } from '../../journal/journal.ts';
import type { ReplayItem } from '../../journal/types.ts';
import {
  MemoryJournalRegion,
  command,
  journalOf,
  limits as journalLimits,
  stream,
} from '../../journal/__tests__/doubles.ts';
import { createOpenDecoder, decodeOpenStream } from '../open-decode.ts';
import { beginFrame, encodeOpenStream, openStreamBytes } from '../open-encode.ts';
import { OPEN_TAGS, readU53, viewOf, writeU53 } from '../open-frame.ts';
import type { OpenStreamLimits } from '../open-types.ts';
import {
  LIMITS,
  bytesOf,
  commandItem,
  concat,
  encodeAll,
  generation,
  headOf,
  recordingSink,
  replayOf,
} from './open-doubles.ts';

const MAX = Number.MAX_SAFE_INTEGER;

describe('u53 fields', () => {
  test('values round trip exactly up to 2^53 - 1', () => {
    const view = viewOf(new Uint8Array(8));
    for (const n of [0, 1, 0xffff_ffff, 0x1_0000_0000, 0x1_0000_0001, 2 ** 52 + 3, MAX]) {
      writeU53(view, 0, n);
      expect(readU53(view, 0)).toBe(n);
    }
    writeU53(view, 0, MAX);
    expect([view.getUint32(0), view.getUint32(4)]).toEqual([0x1f_ffff, 0xffff_ffff]);
  });

  test('a high word of 2^21 or more is refused, never rounded', () => {
    const view = viewOf(new Uint8Array(8));
    view.setUint32(0, 0x20_0000);
    expect(readU53(view, 0)).toBeNull();
    view.setUint32(0, 0xffff_ffff);
    expect(readU53(view, 0)).toBeNull();
  });

  test('a stream at the safe-integer edge decodes to the same numbers', async () => {
    const body = bytesOf(32);
    const head = headOf(body.length, {
      checkpointRevision: MAX - 1,
      checkpointEndSequence: MAX - 2,
    });
    const items: ReplayItem[] = [
      { kind: 'base', revision: MAX - 1, bytes: body },
      commandItem(MAX - 1, MAX - 1, MAX),
      commandItem(MAX, MAX, 1),
    ];
    const { frames, outcome } = await encodeAll(head, replayOf(items).iterable);
    expect(outcome).toMatchObject({ ok: true, lastSequence: MAX, finalRevision: MAX });
    const { sink, record } = recordingSink();
    const result = await decodeOpenStream(
      concat(frames),
      { ...LIMITS, expectedRevision: MAX },
      sink
    );
    expect(result).toMatchObject({ ok: true, lastSequence: MAX, finalRevision: MAX });
    expect(record.base[0].head).toMatchObject({
      checkpointRevision: MAX - 1,
      checkpointEndSequence: MAX - 2,
    });
    expect(record.commands.map((c) => [c.sequence, c.revision, c.requestId])).toEqual([
      [MAX - 1, MAX - 1, MAX],
      [MAX, MAX, 1],
    ]);
  });

  test('an unsafe number is refused on both sides', async () => {
    const replay = replayOf([]);
    const unsafe = headOf(32, { checkpointRevision: MAX + 1 });
    expect((await encodeAll(unsafe, replay.iterable)).outcome).toEqual({
      ok: false,
      reason: 'malformed',
    });
    const step = [{ kind: 'base', revision: 4, bytes: bytesOf(32) }, commandItem(10, 4.5)];
    expect((await encodeAll(headOf(32), replayOf(step as ReplayItem[]).iterable)).outcome).toEqual({
      ok: false,
      reason: 'malformed',
    });
    const begin = beginFrame(headOf(32));
    viewOf(begin).setUint32(5 + 16, 0x20_0000); // The checkpoint revision high word.
    expect(await decodeOpenStream(begin, LIMITS, recordingSink().sink)).toEqual({
      ok: false,
      reason: 'malformed',
    });
  });
});

/** A fake journal base of `chunks` pieces of `size` bytes, made one piece at a time. */
function* fakeChunks(chunks: number, size: number, revision = 4): Generator<ReplayItem> {
  for (let i = 0; i < chunks; i++) yield { kind: 'base', revision, bytes: bytesOf(size, i + 1) };
}

describe('memory limits', () => {
  const CHUNK = 16 * 1024;
  const CHUNKS = 16;
  const BODY = CHUNK * CHUNKS;
  const EXACT = openStreamBytes(BODY, CHUNKS);
  const full: OpenStreamLimits = {
    maxStreamBytes: EXACT,
    maxBodyBytes: BODY,
    maxChunkBytes: CHUNK,
    maxRecordBytes: 64,
  };

  test('a body and a stream that exactly fill their limits pass on both sides', async () => {
    const replay = replayOf(fakeChunks(CHUNKS, CHUNK));
    const { frames, outcome } = await encodeAll(headOf(BODY), replay.iterable, full);
    expect(outcome).toEqual({
      ok: true,
      bytes: EXACT,
      frames: CHUNKS + 2,
      commands: 0,
      lastSequence: 9,
      finalRevision: 4,
    });
    const { sink, record } = recordingSink();
    const decoder = createOpenDecoder(full, sink);
    let result = null;
    for (const frame of frames) result = await decoder.push(frame);
    expect(result).toMatchObject({ ok: true, frames: CHUNKS + 2 });
    expect(record.base[0].pkg.length).toBe(BODY);
    expect(record.base[0].pkg.subarray(CHUNK, 2 * CHUNK)).toEqual(bytesOf(CHUNK, 2));
  });

  test('one byte over the stream limit is refused on both sides, without an end frame', async () => {
    const capped = { ...full, maxStreamBytes: EXACT - 1 };
    const { frames, outcome } = await encodeAll(
      headOf(BODY),
      replayOf(fakeChunks(CHUNKS, CHUNK)).iterable,
      capped
    );
    expect(outcome).toEqual({ ok: false, reason: 'too-large' });
    expect(frames.some((f) => f[0] === OPEN_TAGS.end)).toBe(false);
    const whole = await encodeAll(headOf(BODY), replayOf(fakeChunks(CHUNKS, CHUNK)).iterable, full);
    const { sink } = recordingSink();
    const decoder = createOpenDecoder(capped, sink);
    const results = [];
    for (const frame of whole.frames) results.push(await decoder.push(frame));
    expect(results.at(-1)).toEqual({ ok: false, reason: 'too-large' });
    expect(results.slice(0, -1).every((r) => r === null)).toBe(true);
  });

  test('one byte over the body limit is refused before any replay item or allocation', async () => {
    const replay = replayOf(fakeChunks(CHUNKS + 1, CHUNK));
    const { frames, outcome } = await encodeAll(headOf(BODY + 1), replay.iterable, full);
    expect(outcome).toEqual({ ok: false, reason: 'too-large' });
    expect(frames).toHaveLength(0);
    expect(replay.state.pulled).toBe(0);
    // The decoder refuses at the begin frame, so a stated size never becomes a buffer.
    for (const bodyBytes of [BODY + 1, MAX]) {
      const begin = beginFrame(headOf(bodyBytes));
      const { sink, record } = recordingSink();
      const decoder = createOpenDecoder(full, sink);
      expect(await decoder.push(begin)).toEqual({ ok: false, reason: 'too-large' });
      expect(record.base).toHaveLength(0);
    }
  });

  test('a frame body over its limit is refused from the header alone', async () => {
    const header = new Uint8Array(5 + 54);
    header.set(beginFrame(headOf(BODY)));
    const base = viewOf(header.subarray(54));
    base.setUint8(0, OPEN_TAGS.base);
    base.setUint32(1, 0xffff_ffff);
    expect(await decodeOpenStream(header, full, recordingSink().sink)).toEqual({
      ok: false,
      reason: 'too-large',
    });
  });

  test('a longer journal piece is split to the chunk limit', async () => {
    const replay = replayOf([{ kind: 'base', revision: 4, bytes: bytesOf(BODY) }]);
    const { frames, outcome } = await encodeAll(headOf(BODY), replay.iterable, full);
    expect(outcome).toMatchObject({ ok: true, bytes: EXACT });
    expect(frames.filter((f) => f[0] === OPEN_TAGS.base).map((f) => f.length - 5)).toEqual(
      Array(CHUNKS).fill(CHUNK)
    );
  });
});

describe('streaming', () => {
  test('each command reaches the sink before the encoder pulls the next one', async () => {
    const COUNT = 500;
    const log: string[] = [];
    function* items(): Generator<ReplayItem> {
      yield { kind: 'base', revision: 4, bytes: bytesOf(100) };
      for (let i = 0; i < COUNT; i++) yield commandItem(10 + i, 4 + Math.floor(i / 2));
    }
    const replay = replayOf(items(), log);
    const { sink, record } = recordingSink({}, log);
    const decoder = createOpenDecoder(
      { ...LIMITS, maxStreamBytes: 1 << 20, expectedRevision: 4 + Math.floor((COUNT - 1) / 2) },
      sink
    );
    const gen = encodeOpenStream(headOf(100), replay.iterable, {
      ...LIMITS,
      maxStreamBytes: 1 << 20,
    });
    let step = await gen.next();
    let result = null;
    while (step.done !== true) {
      result = await decoder.push(step.value);
      step = await gen.next();
    }
    expect(step.value).toMatchObject({ ok: true, commands: COUNT });
    expect(result).toMatchObject({ ok: true, commands: COUNT });
    expect(record.commands).toHaveLength(COUNT);
    // After the base, the order is pull, sink, pull, sink: never two pulls in a row.
    const after = log.slice(log.indexOf('sink:base') + 1);
    for (let i = 1; i < after.length; i++) expect(after[i - 1] === after[i]).toBe(false);
  });

  test('a stopped consumer closes the journal replay', async () => {
    const replay = replayOf([
      { kind: 'base', revision: 4, bytes: bytesOf(100) },
      commandItem(10, 5),
      commandItem(11, 6),
    ]);
    const gen = encodeOpenStream(headOf(100), replay.iterable, LIMITS);
    await gen.next();
    await gen.next();
    await gen.return({ ok: false, reason: 'cancelled' });
    expect(replay.state.closed).toBe(true);
  });
});

describe('durable journal replay', () => {
  test('an in-memory journal replays through the stream to the same state', async () => {
    const L = journalLimits(512);
    const region = new MemoryJournalRegion(16 * 1024);
    const base = bytesOf(1500, 9);
    const journal = journalOf(
      await createJournal(region, L, {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: base.length, bytes: stream(base, [97, 1300, 103]).iterable },
      })
    );
    expect(await journal.commit(command(1, 2))).toMatchObject({ kind: 'durable' });
    expect(await journal.commit(command(2, 2, 'noop'))).toMatchObject({ kind: 'durable' });
    expect(await journal.commit(command(3, 3))).toMatchObject({ kind: 'durable' });
    const state = journal.state;
    const head = {
      generation: generation(),
      checkpointRevision: state.base.revision,
      checkpointEndSequence: state.base.endSequence,
      bodyBytes: state.base.bodyBytes,
      bodyKind: 'xlsx' as const,
    };
    const limits = { ...LIMITS, maxChunkBytes: 200 };
    const { frames, outcome } = await encodeAll(head, journal.replay(), limits);
    expect(outcome).toMatchObject({ ok: true, commands: 3, finalRevision: state.revision });
    const { sink, record } = recordingSink();
    const result = await decodeOpenStream(
      concat(frames),
      { ...limits, expectedRevision: state.revision },
      sink
    );
    expect(result).toMatchObject({
      ok: true,
      commands: 3,
      lastSequence: state.sequence,
      finalRevision: 3,
    });
    expect(record.base[0].pkg).toEqual(base);
    expect(record.commands.map((c) => [c.requestId, c.revision, c.text])).toEqual([
      [1, 2, 'op-1'],
      [2, 2, 'noop'],
      [3, 3, 'op-3'],
    ]);
  });
});
