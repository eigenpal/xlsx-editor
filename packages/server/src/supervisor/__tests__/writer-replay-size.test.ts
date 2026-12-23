/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The exact open replay length of a writer journal (server design, sections 2 and 5). A worker
// opens a journal through one job channel body, so a durable edit must never make the stream
// longer than that body: `writerReplayRoom` refuses it before the append. The length counts
// the base frames, one frame for each command (no-op, undo and redo included) and no frame for a
// fence or a pending checkpoint. Small synthetic journals and workbooks in memory only.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { compactJournal } from '../../journal/compact';
import { createJournal, openJournal } from '../../journal/journal';
import { createJournalStorage, type ReplayInfo, storageLimits } from '../../journal/storage';
import type { DurableJournal } from '../../journal/types';
import {
  bytesOf,
  digestOf,
  generation,
  journalOf,
  limits as journalLimitsOf,
  MemoryJournalRegion,
  toyImage,
  toyVerifier,
} from '../../journal/__tests__/doubles';
import { MemoryRegionStore, tinyProfile } from '../../residency/__tests__/doubles';
import { layoutFor } from '../../residency/region-store';
import { StorageLedger } from '../../residency/storage-ledger';
import { encodeOpenStream } from '../../workbook-wire/open';
import { type SupervisorLimitsInput, resolveSupervisorLimits } from '../limits';
import {
  WRITER_REPLAY_COMMAND_BYTES,
  writerOpenBound,
  writerOpenLimits,
  writerReplayBytes,
  writerReplayRoom,
} from '../writer-open';
import { WRITER_LIMITS, cellsOf, editCommand, writerHost } from './writer-host';

const CHUNK = 512;
const L = journalLimitsOf(CHUNK, { receiptLimit: 4 });

/** The replay metadata that `JournalStorage.replayInfo` gives, from a bare journal. */
function infoOf(j: DurableJournal): ReplayInfo {
  const s = j.state;
  const stats = (j as unknown as { replayStats(): ReplayInfo['replay'] }).replayStats();
  return {
    generation: Buffer.from(j.generation()).toString('hex'),
    revision: s.revision,
    sequence: s.sequence,
    writerToken: s.writerToken,
    durableBytes: s.bytes,
    base: { ...s.base, origin: 'upload' },
    pending: s.pending,
    replay: { commands: stats.commands, payloadBytes: stats.payloadBytes, bytes: stats.bytes },
  };
}

/** The bytes of the open stream that the encoder makes from this journal's replay. */
async function encodedBytes(j: DurableJournal): Promise<number> {
  const s = j.state;
  const stream = encodeOpenStream(
    {
      generation: j.generation(),
      checkpointRevision: s.base.revision,
      checkpointEndSequence: s.base.endSequence,
      bodyBytes: s.base.bodyBytes,
      bodyKind: 'xlsx',
    },
    j.replay(),
    { maxStreamBytes: 1 << 20, maxBodyBytes: 1 << 20, maxChunkBytes: CHUNK, maxRecordBytes: 1024 }
  );
  let sent = 0;
  for (;;) {
    const step = await stream.next();
    if (step.done === true) {
      if (!step.value.ok) throw new Error(step.value.reason);
      expect(step.value.bytes).toBe(sent);
      return sent;
    }
    sent += step.value.length;
  }
}

async function* once(bytes: Uint8Array) {
  yield bytes;
}

const record = (requestId: number, revision: number, size: number, writerToken = 1) => ({
  requestId,
  contentDigest: digestOf(`record-${requestId}`),
  revision,
  writerToken,
  payload: bytesOf(size, requestId),
});

describe('the exact replay length', () => {
  test('matches the encoder after edits, no-ops, fences, checkpoints, reopen and compaction', async () => {
    const region = new MemoryJournalRegion(16384);
    const j = journalOf(
      await createJournal(region, L, {
        generation: generation(5),
        writerToken: 1,
        base: { declaredBytes: 1500, bytes: once(bytesOf(1500, 9)) },
      })
    );
    const exact = async (label: string) => {
      expect([label, writerReplayBytes(infoOf(j), CHUNK)]).toEqual([label, await encodedBytes(j)]);
    };
    await exact('base only');
    const commit = async (id: number, revision: number, size: number, token = 1) =>
      expect((await j.commit(record(id, revision, size, token))).kind).toBe('durable');
    await commit(1, 2, 100);
    await commit(2, 2, 7); // A no-op keeps the revision and still replays.
    await commit(3, 3, 0);
    await exact('edits and a no-op');
    expect((await j.fence(2)).kind).toBe('durable');
    await commit(4, 4, 424, 2);
    await exact('after a fence');
    const pending = { revision: 4, declaredBytes: 700, bytes: once(await toyImage(j, 700)) };
    expect((await j.checkpoint(pending)).kind).toBe('durable');
    await commit(5, 5, 50, 2);
    await exact('with a pending checkpoint');
    expect((await j.promote(null, toyVerifier())).kind).toBe('durable');
    expect(infoOf(j).replay).toMatchObject({ commands: 1, payloadBytes: 50 });
    await exact('after the promotion');
    // The reopen scan and a compacted copy rebuild the same counts.
    const reopened = journalOf(await openJournal(region.crashKeepAll(), L));
    expect(infoOf(reopened).replay).toEqual(infoOf(j).replay);
    expect(writerReplayBytes(infoOf(reopened), CHUNK)).toBe(await encodedBytes(reopened));
    const copy = journalOf(await compactJournal(j, new MemoryJournalRegion(16384), toyVerifier()));
    expect(infoOf(copy).replay).toMatchObject({ commands: 1, payloadBytes: 50 });
    expect(writerReplayBytes(infoOf(copy), CHUNK)).toBe(await encodedBytes(copy));
  });

  test('a body that is not a whole number of chunks, and an empty journal tail', async () => {
    for (const size of [1, CHUNK - 1, CHUNK, CHUNK + 1, 3 * CHUNK]) {
      const j = journalOf(
        await createJournal(new MemoryJournalRegion(8192), L, {
          generation: generation(2),
          writerToken: 1,
          base: { declaredBytes: size, bytes: once(bytesOf(size, size)) },
        })
      );
      expect(writerReplayBytes(infoOf(j), CHUNK)).toBe(await encodedBytes(j));
    }
  });
});

// The small valid profile of the review: one session, an idle region that holds the durable
// journal of one 377-byte record, and a job channel of exactly that idle size.
let seed = 421;
// A linear congruential generator: the part stays incompressible, so the package is large.
const extra = Uint8Array.from({ length: 25500 }, () => {
  seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
  return seed >>> 24;
});
const book = buildXlsx({
  sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) + row(2, [c('B2', 2)]) }],
  extraParts: [['custom/kept.bin', 'application/octet-stream', extra]],
});
const RECORD = 377;
const IDLE = book.length + 236 + RECORD + 88 + 112;

function profileLimits(jobBytes: number): SupervisorLimitsInput {
  const t = WRITER_LIMITS.transport!;
  return {
    ...WRITER_LIMITS,
    admission: { workers: 1, sessionLanes: 2 },
    residency: {
      ...WRITER_LIMITS.residency,
      workerSlots: 1,
      activeSessions: 1,
      idleSessions: 1,
      activeStorageBytes: IDLE,
      idleStorageBytes: IDLE,
      ioChunkBytes: CHUNK,
    },
    transport: {
      ...t,
      channels: { ...t.channels, job: { pageBytes: 1024, windowPages: 2, maxBodyBytes: jobBytes } },
    },
  };
}

async function uploadedStorage() {
  const profile = tinyProfile({
    activeStorageBytes: IDLE,
    idleStorageBytes: IDLE,
    saveSlotBytes: 4096,
    totalStorageBytes: 2 * IDLE + 4096,
    ioChunkBytes: CHUNK,
    activeSessions: 1,
    idleSessions: 1,
    workerSlots: 1,
  });
  const ledger = new StorageLedger(new MemoryRegionStore(layoutFor(profile)), CHUNK);
  const access = ledger.access(ledger.reserve('active', 1)!)!;
  const limits = storageLimits(CHUNK, IDLE);
  if (limits === null) throw new Error('limits');
  const made = await createJournalStorage(ledger, access, limits, {
    generation: generation(11),
    writerToken: 1,
    upload: { declaredBytes: book.length, bytes: once(book) },
  });
  if (!made.ok) throw new Error(made.reason);
  return made.storage;
}

const depsOf = (jobBytes: number) => {
  const r = resolveSupervisorLimits(profileLimits(jobBytes));
  if (!r.ok) throw new Error(JSON.stringify(r));
  return { limits: r.value };
};

describe('room for one more durable command', () => {
  test('29,462 stream bytes refused at a 29,445-byte job body', async () => {
    const storage = await uploadedStorage();
    const stream =
      writerReplayBytes(storage.replayInfo(), CHUNK) + WRITER_REPLAY_COMMAND_BYTES + RECORD;
    expect({ idle: IDLE, stream }).toEqual({ idle: 29445, stream: 29462 });
    expect(writerReplayRoom(depsOf(IDLE), storage, RECORD)).toBe(false);
    // Control: the job body of the exact stream takes the record, and one byte less does not.
    expect(writerReplayRoom(depsOf(stream), storage, RECORD)).toBe(true);
    expect(writerReplayRoom(depsOf(stream - 1), storage, RECORD)).toBe(false);
    expect(writerReplayRoom(depsOf(IDLE), storage, RECORD - 17)).toBe(true);
    expect(writerReplayRoom(depsOf(IDLE), storage, RECORD - 16)).toBe(false);
    // After the append, the stream is exactly that long and opens only at that job body.
    const out = await storage.journal.commit(record(1, 2, RECORD));
    expect(out.kind).toBe('durable');
    const info = storage.replayInfo();
    expect(writerReplayBytes(info, CHUNK)).toBe(stream);
    expect(writerOpenBound(info, writerOpenLimits(depsOf(stream), storage))).toBe(stream);
    expect(writerOpenBound(info, writerOpenLimits(depsOf(IDLE), storage))).toBeNull();
    // The full journal frame includes bytes that the worker never receives.
    const two = stream + WRITER_REPLAY_COMMAND_BYTES + RECORD;
    expect(writerReplayRoom(depsOf(two - 1), storage, RECORD)).toBe(false);
    expect(writerReplayRoom(depsOf(two), storage, RECORD)).toBe(true);
    expect((await storage.journal.fence(2)).kind).toBe('durable');
    expect(writerReplayRoom(depsOf(two), storage, RECORD)).toBe(true);
    // No room for a second record at that body: the next edit is refused, not stranded.
    expect(writerReplayRoom(depsOf(stream), storage, 0)).toBe(false);
  });

  test('bad record lengths and records past the open record bound are refused', async () => {
    const storage = await uploadedStorage();
    const deps = depsOf(64 * 1024);
    for (const bad of [-1, 1.5, Number.NaN, Number.MAX_SAFE_INTEGER + 1]) {
      expect(writerReplayRoom(deps, storage, bad)).toBe(false);
    }
    const max = writerOpenLimits(deps, storage).maxRecordBytes;
    expect(writerReplayRoom(depsOf(1 << 20), storage, max)).toBe(true);
    expect(writerReplayRoom(depsOf(1 << 20), storage, max + 1)).toBe(false);
  });

  for (const body of [29445, 29461]) {
    test(`refuse before appending when replay would exceed ${body} bytes`, async () => {
      const host = writerHost({ limits: profileLimits(body) });
      try {
        const first = await host.open(book);
        if (!first.ok || !first.value.writerGeneration) throw new Error('open');
        const generation = first.value.writerGeneration;
        const command = editCommand({
          generation,
          requestId: 1,
          baseRevision: 1,
          cells: [['B2', 31]],
        });
        const syncs = host.store.syncs;
        expect(await host.write(command, generation)).toEqual({
          ok: false,
          reason: 'write-capacity',
          revision: 1,
        });
        expect(host.store.syncs).toBe(syncs);
        await host.advance(100);
        expect(await host.open()).toMatchObject({
          ok: true,
          value: { mode: 'recover', workbook: { revision: 1 } },
        });
        expect(cellsOf((await host.view(1)).page)).toEqual({ A1: 1, B2: 2 });
        host.exec.workers.at(-1)!.pressure = 'recycle-soon';
        await host.advance(200);
        expect(await host.open()).toMatchObject({
          ok: true,
          value: { mode: 'restore', workbook: { revision: 1 } },
        });
        expect(cellsOf((await host.view(1)).page)).toEqual({ A1: 1, B2: 2 });
        expect(host.supervisor.counters().residency.workerLosses).toBe(0);
      } finally {
        await host.settle(host.supervisor.close());
      }
    });
  }

  test('control: at the 29,462-byte job body the edit commits, restores and stays exactly-once', async () => {
    const host = writerHost({ limits: profileLimits(29462) });
    try {
      const first = await host.open(book);
      if (!first.ok) throw new Error(JSON.stringify(first));
      const generation = first.value.writerGeneration!;
      const command = editCommand({
        generation,
        requestId: 1,
        baseRevision: 1,
        cells: [['B2', 31]],
      });
      expect(await host.write(command, generation)).toMatchObject({
        ok: true,
        answer: { kind: 'committed', receipt: { requestId: 1, revision: 2 } },
      });
      host.exec.workers[0]!.pressure = 'recycle-soon';
      await host.advance(200);
      expect(host.supervisor.counters().residency.evictionsCompleted).toBe(1);
      expect(await host.open()).toMatchObject({
        ok: true,
        value: { mode: 'restore', workbook: { revision: 2 } },
      });
      expect(cellsOf((await host.view(2)).page)).toEqual({ A1: 1, B2: 31 });
      expect(await host.write(command, generation)).toMatchObject({
        ok: true,
        answer: { kind: 'duplicate', receipt: { revision: 2 } },
      });
    } finally {
      await host.settle(host.supervisor.close());
    }
  });
});
