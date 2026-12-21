/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Loads a durable session journal into a new editable worker (server task 2.3; design section 5,
 * "Keep a bounded durable checkpoint" and replay). It mirrors `openStored` in `workbook-io.ts`,
 * but the request body is the open replay stream (`workbook-wire/open.ts`) over
 * `journal.replay()`: the checkpoint body, then every journaled command after it. The supervisor
 * never parses the package, a receipt snapshot or a command record: those bytes stay opaque here,
 * and only the worker decodes them.
 *
 * Bounds: the stream must fit the job channel body (`transport.channels.job.maxBodyBytes`). The
 * request declares a bound at least as large as the exact stream of the journal state
 * (`writerReplayBytes`), and the encoder refuses a frame past it. A write keeps that length inside the job channel before its
 * durable append (`writerReplayRoom`), so every acknowledged edit can be opened again. A base frame is at most the journal chunk, a command payload at most
 * `WRITE_RECORD_MAX_BYTES`. Memory: one frame at a time and an 8-byte compound prefix; the journal
 * replay reads its frames again, so nothing grows with the journal.
 *
 * The `begin` frame states the receipt window of the journal (`JournalLimits.receiptLimit`). The
 * worker keeps exactly that window, so a request id that the journal dropped is expired in the
 * worker too, for an exact retry and for a changed one alike.
 *
 * State: everything belongs to one call. The replay iterator and the encoder close when the body
 * ends, fails or is cancelled (`for await` and `finally`), and the abort controller stops the
 * encoder when the operation ends first. Nothing is published unless every check below passes.
 */
import type { JournalStorage, ReplayInfo } from '../journal/storage';
import type { ReplayItem } from '../journal/types';
import { collectBody } from '../transport/incoming';
import {
  OPEN_COMMAND_FIXED_BYTES,
  OPEN_COMPOUND_PREFIX_BYTES,
  OPEN_FRAME_HEADER_BYTES,
  type OpenEncodeOutcome,
  type OpenStreamHead,
  type OpenStreamLimits,
  encodeOpenStream,
  openStreamBytes,
  validReceiptWindow,
} from '../workbook-wire/open';
import { WRITE_RECORD_MAX_BYTES } from '../workbook-wire/write';
import { OPEN_SUMMARY_BYTES, type OpenReply, decodeOpenSummary } from '../workbook/protocol';
import { type MaintenanceDeps, maintenanceExhausted } from './maintenance';
import type { ReplyMetadata } from './metadata';

/** The u53 bound: the high word of a big-endian 8-byte length stays below 2^21. */
const U53_HIGH_LIMIT = 2 ** 21;

/**
 * The stream limits of one open. The worker must decode with limits at least as large:
 * `writerHandlers({ maxInputBytes: transport.channels.job.maxBodyBytes, maxChunkBytes:
 * residency.ioChunkBytes, ... })`, whose record bound is `WRITE_RECORD_MAX_BYTES`.
 */
export function writerOpenLimits(
  deps: Pick<MaintenanceDeps, 'limits'>,
  storage: Pick<JournalStorage, 'limits'>
): OpenStreamLimits {
  const job = deps.limits.transport.channels.job.maxBodyBytes;
  return {
    maxStreamBytes: job,
    maxBodyBytes: job,
    maxChunkBytes: storage.limits.journal.chunkBytes,
    maxRecordBytes: WRITE_RECORD_MAX_BYTES,
  };
}

/** The open stream bytes of one command frame besides its record. */
export const WRITER_REPLAY_COMMAND_BYTES = OPEN_FRAME_HEADER_BYTES + OPEN_COMMAND_FIXED_BYTES;

/**
 * The exact open stream length of this journal state: `begin`, the base body in frames of at most
 * the chunk (as `journal.replay()` gives it), `base-end`, one frame for each command after the
 * base (an undo, a redo or a no-op included) and `end`. Fences and pending checkpoints give no
 * frame. A compound base is one body like an upload.
 */
export function writerReplayBytes(info: ReplayInfo, chunkBytes: number): number {
  const chunks = Math.ceil(info.base.bodyBytes / chunkBytes);
  return (
    openStreamBytes(info.base.bodyBytes, chunks) +
    info.replay.commands * WRITER_REPLAY_COMMAND_BYTES +
    info.replay.payloadBytes
  );
}

/**
 * The declared body bound of an open: at most the job channel, and at least the stream. The open
 * stream of a command is shorter than its journal frame (29 bytes besides its payload, against a
 * 48-byte header and the 40-byte prefix), so the base frames plus the journal bytes after the base
 * leave room for a replay that cuts its base into more pieces. `null`: the base body is past
 * `maxBodyBytes`, or the exact stream (`writerReplayBytes`) is past `maxStreamBytes`, so no worker
 * can open this journal through the job channel.
 */
export function writerOpenBound(info: ReplayInfo, limits: OpenStreamLimits): number | null {
  if (info.base.bodyBytes > limits.maxBodyBytes) return null;
  const exact = writerReplayBytes(info, limits.maxChunkBytes);
  if (exact > limits.maxStreamBytes) return null;
  const chunks = Math.ceil(info.base.bodyBytes / limits.maxChunkBytes);
  const base = openStreamBytes(info.base.bodyBytes, chunks);
  return Math.min(limits.maxStreamBytes, Math.max(exact, base + info.replay.bytes));
}

/**
 * True when the journal of `storage` can take one more command with a `recordBytes` record and
 * still open in a worker of `deps`: the record fits the open record bound and the stream after
 * the append fits the job channel. Call it, with no await between, right before
 * `journal.commit`; a `false` is a refusal before any byte (a write-capacity refusal).
 */
export function writerReplayRoom(
  deps: Pick<MaintenanceDeps, 'limits'>,
  storage: Pick<JournalStorage, 'limits' | 'replayInfo'>,
  recordBytes: number
): boolean {
  if (!Number.isSafeInteger(recordBytes) || recordBytes < 0) return false;
  const limits = writerOpenLimits(deps, storage);
  if (recordBytes > limits.maxRecordBytes) return false;
  const info = storage.replayInfo();
  if (info.base.bodyBytes > limits.maxBodyBytes) return false;
  // Journal headers, fences and pending checkpoints do not travel over this channel.
  const sent = writerReplayBytes(info, limits.maxChunkBytes);
  return sent + WRITER_REPLAY_COMMAND_BYTES + recordBytes <= limits.maxStreamBytes;
}

/** The package length of a compound body after its prefix, or null for a bad prefix. */
function packageBytes(prefix: Uint8Array, bodyBytes: number): number | null {
  const view = new DataView(prefix.buffer, prefix.byteOffset, OPEN_COMPOUND_PREFIX_BYTES);
  const high = view.getUint32(0);
  if (high >= U53_HIGH_LIMIT) return null;
  const snapshot = high * 2 ** 32 + view.getUint32(4);
  // The receipt snapshot stays opaque; the worker decodes it exactly. The package is never empty.
  const pkg = bodyBytes - OPEN_COMPOUND_PREFIX_BYTES - snapshot;
  return pkg > 0 ? pkg : null;
}

/**
 * Checks the replay against the journal state that the open read in the same turn: the compound
 * prefix of a promoted base, the command count and the final revision. A bad prefix replaces the
 * rest with a `failed` item, and a count or revision mismatch adds one after the last item, so
 * the encoder stops before its `end` frame.
 */
async function* checkedReplay(
  replay: AsyncIterable<ReplayItem>,
  info: ReplayInfo,
  found: { pkg: number | null }
): AsyncGenerator<ReplayItem> {
  const compound = info.base.origin === 'promoted';
  const prefix = new Uint8Array(OPEN_COMPOUND_PREFIX_BYTES);
  let have = 0;
  let commands = 0;
  let revision = info.base.revision;
  const corrupt: ReplayItem = { kind: 'failed', reason: 'corrupt' };
  if (!compound) found.pkg = info.base.bodyBytes;
  for await (const item of replay) {
    if (item.kind === 'base' && compound && have < prefix.length) {
      // The prefix can span journal pieces.
      const take = item.bytes.subarray(0, prefix.length - have);
      prefix.set(take, have);
      have += take.length;
      if (have === prefix.length) {
        found.pkg = packageBytes(prefix, info.base.bodyBytes);
        if (found.pkg === null) {
          yield corrupt;
          return;
        }
      }
    }
    if (item.kind === 'command') {
      commands += 1;
      revision = item.revision;
    }
    yield item;
    if (item.kind === 'failed') return;
  }
  if (found.pkg === null || commands !== info.replay.commands || revision !== info.revision)
    yield corrupt;
}

/**
 * Opens the journal of `storage` in the worker of `deps`: a new editable writer at the journal
 * revision. Returns its summary, `over-budget` for a load that completed past its CPU or elapsed
 * budget by the final readings (`maintenanceExhausted`), or null on any other fault: a closed or
 * unbound journal, a stream that does not fit the job channel, a replay fault, a worker refusal,
 * a cancelled or lost operation, or a reply that does not match the journal.
 *
 * Checks before the summary counts: the stream went out whole and ended with its `end` frame
 * (exact byte count), the journal did not move during the open, the reply carries the journal
 * revision, the summary decodes in the current protocol version at that revision, and its
 * compressed byte count equals the package bytes of the base (after the snapshot of a compound
 * body). The worker decodes attacker-controlled bytes, so none of these checks trusts its reply.
 */
export async function openJournalWorkbook(
  deps: MaintenanceDeps,
  storage: JournalStorage
): Promise<OpenReply | 'over-budget' | null> {
  const journal = storage.journal;
  if (!storage.bound || journal.state.closed) return null;
  const limits = writerOpenLimits(deps, storage);
  // The state and the replay are read in one turn: the replay ends at the durable size of now.
  const info = storage.replayInfo();
  const replay = journal.replay();
  const bound = writerOpenBound(info, limits);
  if (bound === null) return null;
  // The worker keeps the receipt window of this journal, so both expire a request id together.
  const receiptWindow = storage.limits.journal.receiptLimit;
  if (!validReceiptWindow(receiptWindow)) return null;
  const generation = journal.generation();
  const head: OpenStreamHead = {
    generation,
    checkpointRevision: info.base.revision,
    checkpointEndSequence: info.base.endSequence,
    bodyBytes: info.base.bodyBytes,
    bodyKind: info.base.origin === 'promoted' ? 'compound' : 'xlsx',
    receiptWindow,
  };
  const found: { pkg: number | null } = { pkg: null };
  const abort = new AbortController();
  let sent = 0;
  let outcome: OpenEncodeOutcome | null = null;
  async function* frames(): AsyncGenerator<Uint8Array> {
    const encoder = encodeOpenStream(
      head,
      checkedReplay(replay, info, found),
      { ...limits, maxStreamBytes: bound as number },
      abort.signal
    );
    try {
      for (;;) {
        const step = await encoder.next();
        if (step.done === true) {
          outcome = step.value;
          // A refused stream has no `end` frame; failing the body makes the operation fail too.
          if (!outcome.ok) throw new Error('replay');
          return;
        }
        sent += step.value.length;
        yield step.value;
      }
    } finally {
      await encoder.return(undefined as unknown as OpenEncodeOutcome);
    }
  }
  let reply: ReplyMetadata | null = null;
  let summary: OpenReply | undefined;
  const ticket = deps.runner.enqueue({
    command: 'open',
    job: 0,
    attempt: 1,
    revision: info.revision,
    replyMaxBytes: OPEN_SUMMARY_BYTES,
    body: { maxBytes: bound, chunks: frames() },
    cpuRemainingMicros: deps.limits.own.maintenanceCpuMicros,
    elapsedRemainingMs: deps.limits.own.maintenanceElapsedMs,
    lane: 'job',
    onReply: async (meta, body) => {
      reply = meta;
      if (meta.status !== 'ok') return body.discard();
      const read = await collectBody(body, OPEN_SUMMARY_BYTES);
      if (read.ok) summary = decodeOpenSummary(read.bytes);
    },
  });
  if (ticket === undefined) return null;
  let result;
  try {
    result = await ticket.done;
  } finally {
    abort.abort();
  }
  deps.ended('open', result);
  if (maintenanceExhausted(result, deps.limits)) return 'over-budget';
  const meta = reply as ReplyMetadata | null;
  const done = outcome as OpenEncodeOutcome | null;
  if (result.end !== 'completed' || meta === null || meta.revision !== info.revision) return null;
  // The worker cannot answer for a stream that it did not get whole: the encoder must have ended.
  if (done === null || !done.ok || done.bytes !== sent) return null;
  // A write during the open would leave the worker behind the journal.
  const now = journal.state;
  if (now.closed || now.sequence !== info.sequence || now.revision !== info.revision) return null;
  return summary !== undefined &&
    summary.revision === info.revision &&
    found.pkg !== null &&
    summary.work.compressedBytes === found.pkg
    ? summary
    : null;
}
