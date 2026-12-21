/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor durable journal (design section 2, "Durable edits", and section 6, "Storage").
// One writer appends frames to one region. The commit point of every frame is the sync after its
// last byte. Every check that can refuse runs before the first byte, so a refusal writes nothing.
// A store failure after the first byte rewinds the tail, closes the journal and reports `unknown`,
// because the frame can still be durable. The owner then reopens with `openJournal`.
import { createHash } from 'node:crypto';
import {
  BEGIN_PAYLOAD_BYTES,
  COMMAND_PREFIX_BYTES,
  commandPayload,
  DIGEST_BYTES,
  encodeFrame,
  END_FIXED_BYTES,
  GENERATION_BYTES,
  HEADER_BYTES,
  OPEN_PAYLOAD_BYTES,
  PROMOTE_PAYLOAD_BYTES,
  SNAPSHOT_FIXED_BYTES,
  u64Payload,
  writeU64,
} from './frame.ts';
import { checkLimits } from './limits.ts';
import { ReceiptWindow } from './receipts.ts';
import type { JournalRegion } from './region.ts';
import { type CheckpointRef, copyBytes, scanJournal, type ScanState } from './scan.ts';
import { replayJournal } from './replay.ts';
import { type PlanSource, verifyReplay } from './verify.ts';
import {
  type AdmitResult,
  type AppendOutcome,
  type CheckpointImage,
  type CheckpointState,
  type CommandRecord,
  type CommitOutcome,
  type ControlRefusal,
  type DurableJournal,
  isCount,
  isPositiveId,
  type JournalCounters,
  type JournalLimits,
  type JournalResult,
  type JournalState,
  type ReceiptLookup,
  type ReplayItem,
  type ReplayVerifier,
} from './types.ts';

type Closed = 'store' | 'compacted';

export interface ReplayStats {
  readonly origin: 'upload' | 'promoted';
  /** Command frames that a replay gives after the base body. */
  readonly commands: number;
  /** The payload bytes of those commands: the records, without the journal prefix. */
  readonly payloadBytes: number;
  /** Bytes after the base checkpoint that a replay reads. */
  readonly bytes: number;
}

/** Where the bytes of the source of a compaction are. */
export interface CopyPlan {
  readonly region: JournalRegion;
  readonly limits: JournalLimits;
  readonly openEnd: number;
  readonly baseOffset: number;
  readonly size: number;
}

/** Outcome of a checkpoint body write. */
type BodyWrite = 'ok' | 'source' | 'store';

const refused = (reason: ControlRefusal): AppendOutcome => ({ kind: 'refused', reason });
const UNKNOWN = { kind: 'unknown' } as const;

export class Journal implements DurableJournal {
  readonly #region: JournalRegion;
  readonly #limits: JournalLimits;
  readonly #s: ScanState;
  #closed: Closed | null = null;
  #busy = false;
  #c = {
    commits: 0,
    duplicates: 0,
    refusals: 0,
    unknown: 0,
    checkpoints: 0,
    promotions: 0,
    fences: 0,
    tornBytes: 0,
  };

  /** @internal Use `createJournal` or `openJournal`. */
  constructor(region: JournalRegion, limits: JournalLimits, state: ScanState, tornBytes = 0) {
    this.#region = region;
    this.#limits = limits;
    this.#s = state;
    this.#c.tornBytes = tornBytes;
  }

  get state(): JournalState {
    const s = this.#s;
    return {
      revision: s.revision,
      sequence: s.sequence,
      writerToken: s.writerToken,
      bytes: s.size,
      capacity: this.#region.capacity,
      base: view(s.base as CheckpointRef),
      pending: s.pending === null ? null : view(s.pending),
      receipts: s.receipts.size,
      closed: this.#closed !== null,
    };
  }

  generation(): Uint8Array {
    return copyBytes(this.#s.generation);
  }

  counters(): JournalCounters {
    return { ...this.#c };
  }

  lookup(requestId: number, contentDigest: Uint8Array): ReceiptLookup {
    if (this.#closed !== null) return { kind: 'closed' };
    if (!isPositiveId(requestId) || !isDigest(contentDigest)) return { kind: 'conflict' };
    return this.#s.receipts.lookup(requestId, contentDigest);
  }

  admit(payloadBytes: number): AdmitResult {
    if (this.#closed !== null) return 'closed';
    if (!isCount(payloadBytes) || payloadBytes > this.#limits.maxPayloadBytes) return 'too-large';
    const frame = HEADER_BYTES + COMMAND_PREFIX_BYTES + payloadBytes;
    return this.#fits(frame + this.#limits.reserveBytes) ? 'ok' : 'capacity';
  }

  async commit(c: CommandRecord): Promise<CommitOutcome> {
    const no = (reason: Extract<CommitOutcome, { kind: 'refused' }>['reason']): CommitOutcome => {
      this.#c.refusals++;
      return { kind: 'refused', reason };
    };
    const ready = this.#ready();
    if (ready !== null) return no(ready);
    // Keep the reservation through publication. Another command may run in the microtask
    // between completion of an append and the continuation of its caller.
    return this.#exclusive(async (): Promise<CommitOutcome> => {
      const s = this.#s;
      // Read every field once, and copy the digest, before the first await: a later change to the
      // record reaches neither the frame nor the receipt, so the cached receipt matches the frame.
      const { requestId, revision, writerToken, payload: body, contentDigest } = c;
      if (!isPositiveId(requestId) || !isDigest(contentDigest)) return no('invalid');
      if (!(body instanceof Uint8Array) || !isPositiveId(writerToken)) return no('invalid');
      const digest = copyBytes(contentDigest);
      if (writerToken < s.writerToken) return no('stale-writer');
      if (writerToken > s.writerToken) return no('unfenced');
      const seen = s.receipts.lookup(requestId, digest);
      if (seen.kind === 'duplicate') {
        this.#c.duplicates++;
        return { kind: 'duplicate', revision: seen.revision };
      }
      if (seen.kind !== 'new') return no(seen.kind === 'conflict' ? 'conflict' : 'expired');
      if (revision !== s.revision && revision !== s.revision + 1) return no('revision');
      const admit = this.admit(body.byteLength);
      if (admit !== 'ok') return no(admit === 'closed' ? 'closed' : admit);
      // `commandPayload` copies the caller's bytes into the frame payload.
      const payload = commandPayload(requestId, digest, body);
      const sequence = s.sequence + 1;
      const frame = encodeFrame('command', sequence, revision, s.writerToken, payload);
      if (!(await this.#append(frame))) return UNKNOWN;
      s.size += frame.byteLength;
      s.receipts.record(requestId, revision, digest);
      s.revision = revision;
      s.sequence = sequence;
      s.commandsSinceBase++;
      s.commandsSincePending++;
      // From the frame payload, which the journal owns: the caller can detach or change `body`
      // during the append.
      s.payloadBytesSinceBase += payload.byteLength - COMMAND_PREFIX_BYTES;
      s.payloadBytesSincePending += payload.byteLength - COMMAND_PREFIX_BYTES;
      this.#c.commits++;
      return { kind: 'durable', revision, sequence };
    });
  }

  async fence(writerToken: number): Promise<AppendOutcome> {
    const ready = this.#ready();
    if (ready !== null) return this.#refuse(ready);
    return this.#exclusive(async (): Promise<AppendOutcome> => {
      if (!isPositiveId(writerToken)) return this.#refuse('invalid');
      if (writerToken <= this.#s.writerToken) return this.#refuse('stale-writer');
      if (!this.#fits(HEADER_BYTES)) return this.#refuse('capacity');
      const s = this.#s;
      const frame = encodeFrame(
        'fence',
        s.sequence + 1,
        s.revision,
        writerToken,
        new Uint8Array(0)
      );
      if (!(await this.#append(frame))) return UNKNOWN;
      s.size += frame.byteLength;
      s.writerToken = writerToken;
      s.sequence += 1;
      this.#c.fences++;
      return { kind: 'durable', sequence: s.sequence };
    });
  }

  /**
   * Promotes the pending checkpoint to the base. `retainedSince` is the sequence of the command
   * that created the oldest retained undo or redo entry, or `null` when both stacks are empty. A
   * command at or before the pending checkpoint can only replay from the old base, so promotion
   * waits until no retained entry is that old.
   *
   * That check is necessary, not sufficient: an undo after the checkpoint can use an entry from
   * before it, and a later edit can clear the redo entry that it made. So `verify` replays the
   * pending checkpoint with every command after it before the promotion frame is written. The
   * journal stays busy while it runs, and only the answer `true` promotes.
   */
  async promote(retainedSince: number | null, verify: ReplayVerifier): Promise<AppendOutcome> {
    const ready = this.#ready();
    if (ready !== null) return this.#refuse(ready);
    return this.#exclusive(async (): Promise<AppendOutcome> => {
      const s = this.#s;
      const pending = s.pending;
      if (pending === null) return this.#refuse('no-pending');
      if (typeof verify !== 'function') return this.#refuse('invalid');
      if (retainedSince !== null && (!isPositiveId(retainedSince) || retainedSince > s.sequence)) {
        return this.#refuse('invalid');
      }
      if (retainedSince !== null && retainedSince <= pending.endSequence) {
        return this.#refuse('retained');
      }
      if (!this.#fits(HEADER_BYTES + PROMOTE_PAYLOAD_BYTES)) return this.#refuse('capacity');
      const source = this.basePlan();
      const candidate = this.#plan(pending, 'promoted', s.commandsSincePending);
      const verified = await verifyReplay(
        verify,
        'promote',
        s.revision,
        s.sequence,
        source,
        candidate
      );
      if (!verified) return this.#refuse('unverified');
      // The journal was busy, so its state is the same. The region must be the same too, and it
      // must still hold the claim: no wait comes between this check and the append.
      if (this.#region.bound === false) return this.#refuse('unbound');
      if (this.#region.size !== s.size) {
        this.#closed = 'store';
        return this.#refuse('closed');
      }
      const payload = u64Payload(pending.beginSequence);
      const frame = encodeFrame('promote', s.sequence + 1, s.revision, s.writerToken, payload);
      if (!(await this.#append(frame))) return UNKNOWN;
      s.size += frame.byteLength;
      s.base = pending;
      s.pending = null;
      s.baseOrigin = 'promoted';
      s.commandsSinceBase = s.commandsSincePending;
      s.commandsSincePending = 0;
      s.payloadBytesSinceBase = s.payloadBytesSincePending;
      s.payloadBytesSincePending = 0;
      s.sequence += 1;
      this.#c.promotions++;
      return { kind: 'durable', sequence: s.sequence };
    });
  }

  /**
   * Writes a checkpoint of the current revision. It becomes the pending checkpoint, or the base
   * when there is no base yet. The capacity check covers the whole checkpoint before the first byte.
   */
  async checkpoint(input: CheckpointImage): Promise<AppendOutcome> {
    const ready = this.#ready();
    if (ready !== null) return this.#refuse(ready);
    return this.#exclusive(async (): Promise<AppendOutcome> => {
      // One read of each field: the capacity check and the write use the same declared length.
      const image = imageOf(input);
      if (!isCount(image.declaredBytes)) return this.#refuse('invalid');
      if (image.revision !== this.#s.revision) return this.#refuse('revision');
      if (!this.#fits(this.#checkpointBytes(image.declaredBytes) + this.#limits.reserveBytes)) {
        return this.#refuse('capacity');
      }
      const r = await this.#writeCheckpoint(image);
      if (r === 'store') return UNKNOWN;
      if (r === 'source') return this.#refuse('source');
      this.#c.checkpoints++;
      return { kind: 'durable', sequence: this.#s.sequence };
    });
  }

  /** The base body, then every command after it. A closed journal replays nothing. */
  replay(): AsyncIterable<ReplayItem> {
    const base = this.#s.base as CheckpointRef;
    const end = this.#closed === null ? this.#s.size : -1;
    return replayJournal(this.#region, this.#limits, base, end);
  }

  // ---------------------------------------------------------------- internal, for this module

  /** @internal Takes the journal for a compaction. `null` when it is closed or busy. */
  lockForCopy(): CopyPlan | null {
    if (this.#ready() !== null) return null;
    this.#busy = true;
    const base = this.#s.base as CheckpointRef;
    return {
      region: this.#region,
      limits: this.#limits,
      openEnd: this.#s.openEnd,
      baseOffset: base.beginOffset,
      size: this.#s.size,
    };
  }

  /**
   * @internal True while the region still holds the claim and exactly the bytes of `plan`. The
   * journal is locked for the copy, so its own state cannot change. A compaction checks it after
   * its last wait, before the source retires.
   */
  copyIntact(plan: CopyPlan): boolean {
    return this.#region.bound !== false && this.#region.size === plan.size;
  }

  /** @internal True while the journal is open, idle and its region holds its bytes, claimed. */
  intact(): boolean {
    return this.#ready() === null && this.#region.bound !== false;
  }

  /** @internal Ends a compaction. A verified copy retires this journal. */
  unlockCopy(retire: boolean): void {
    this.#busy = false;
    if (retire) this.#closed = 'compacted';
  }

  /** @internal Bounded replay metadata: numbers only. */
  replayStats(): ReplayStats {
    const s = this.#s;
    const base = s.base as CheckpointRef;
    return {
      origin: s.baseOrigin,
      commands: s.commandsSinceBase,
      payloadBytes: s.payloadBytesSinceBase,
      bytes: s.size - base.endOffset,
    };
  }

  /** @internal The replay of the current base, for a verifier. Reads nothing until it runs. */
  basePlan(): PlanSource {
    const s = this.#s;
    return this.#plan(s.base as CheckpointRef, s.baseOrigin, s.commandsSinceBase);
  }

  /** @internal The receipt window, for the compaction check. */
  receiptsForCheck(): ReceiptWindow {
    return this.#s.receipts;
  }

  /** @internal Writes the `open` frame of a new journal. */
  async writeOpen(): Promise<boolean> {
    const s = this.#s;
    const payload = new Uint8Array(OPEN_PAYLOAD_BYTES);
    payload.set(s.generation, 0);
    // The imported cache generation is 0.
    writeU64(new DataView(payload.buffer), GENERATION_BYTES, 0);
    const frame = encodeFrame('open', 1, 1, s.writerToken, payload);
    if (!(await this.#append(frame, false))) return false;
    s.size += frame.byteLength;
    s.sequence = 1;
    s.openEnd = frame.byteLength;
    return true;
  }

  /** @internal Writes the base of a new journal. */
  writeBase(image: CheckpointImage): Promise<BodyWrite> {
    return this.#exclusive(() => this.#writeCheckpoint(image));
  }

  // ---------------------------------------------------------------- private

  #ready(): 'closed' | 'busy' | null {
    if (this.#closed !== null) return 'closed';
    if (this.#busy) return 'busy';
    // The region changed under the journal: no write may follow.
    if (this.#region.size !== this.#s.size) {
      this.#closed = 'store';
      return 'closed';
    }
    return null;
  }

  /** A replay from `base` to the durable size now. Frames written later are not part of it. */
  #plan(base: CheckpointRef, origin: PlanSource['origin'], commands: number): PlanSource {
    const end = this.#s.size;
    return {
      origin,
      base: view(base),
      commands,
      bytes: base.bodyBytes + (end - base.endOffset),
      replay: () =>
        replayJournal(this.#region, this.#limits, base, this.#closed === null ? end : -1),
    };
  }

  #refuse(reason: ControlRefusal): AppendOutcome {
    this.#c.refusals++;
    return refused(reason);
  }

  #fits(bytes: number): boolean {
    return bytes <= this.#region.capacity - this.#s.size;
  }

  #checkpointBytes(declared: number): number {
    return 2 * HEADER_BYTES + BEGIN_PAYLOAD_BYTES + declared + this.#endPayloadBytes();
  }

  #endPayloadBytes(): number {
    return END_FIXED_BYTES - SNAPSHOT_FIXED_BYTES + this.#s.receipts.encodedBytes();
  }

  async #exclusive<T>(run: () => Promise<T>): Promise<T> {
    this.#busy = true;
    try {
      return await run();
    } finally {
      this.#busy = false;
    }
  }

  /**
   * Writes one frame. The caller publishes the new end offset together with
   * the sequence, revision and receipt, without an intervening await. Replay
   * reads only through that published offset.
   */
  async #append(frame: Uint8Array, sync = true): Promise<boolean> {
    const start = this.#s.size;
    const r = await this.#region.append(frame);
    if (!r.ok || r.offset !== start) return this.#fail(start);
    if (sync && !(await this.#region.sync())) return this.#fail(start);
    return true;
  }

  async #fail(start: number): Promise<false> {
    this.#closed = 'store';
    this.#c.unknown++;
    await this.#region.rewind(start);
    return false;
  }

  async #lost(start: number): Promise<'store'> {
    await this.#fail(start);
    return 'store';
  }

  async #writeCheckpoint(image: CheckpointImage): Promise<BodyWrite> {
    const s = this.#s;
    const start = s.size;
    const beginSequence = s.sequence + 1;
    const declared = image.declaredBytes;
    const begin = encodeFrame(
      'checkpoint-begin',
      beginSequence,
      s.revision,
      s.writerToken,
      u64Payload(declared)
    );
    const beginAt = await this.#region.append(begin);
    if (!beginAt.ok || beginAt.offset !== start) return this.#lost(start);
    const bodyOffset = start + begin.byteLength;
    const body = await this.#streamBody(image.bytes, declared, bodyOffset);
    if (body.kind !== 'ok') {
      if (body.kind === 'store') return this.#lost(start);
      // A source fault is not a store fault: drop the bytes and keep the journal open.
      if (!(await this.#region.rewind(start)) || this.#region.size !== start) {
        this.#closed = 'store';
        this.#c.unknown++;
        return 'store';
      }
      return 'source';
    }
    const endPayload = new Uint8Array(this.#endPayloadBytes());
    endPayload.set(body.digest, 0);
    const view = new DataView(endPayload.buffer);
    writeU64(view, DIGEST_BYTES, declared);
    writeU64(view, DIGEST_BYTES + 8, beginSequence);
    s.receipts.encode(endPayload, DIGEST_BYTES + 16);
    const endSequence = beginSequence + 1;
    const end = encodeFrame('checkpoint-end', endSequence, s.revision, s.writerToken, endPayload);
    const endAt = await this.#region.append(end);
    const endOffset = bodyOffset + declared + end.byteLength;
    if (!endAt.ok || endAt.offset !== bodyOffset + declared) return this.#lost(start);
    if (!(await this.#region.sync())) return this.#lost(start);
    const ref: CheckpointRef = {
      revision: s.revision,
      beginSequence,
      endSequence,
      beginOffset: start,
      bodyOffset,
      bodyBytes: declared,
      endOffset,
    };
    if (s.base === null) s.base = ref;
    else s.pending = ref;
    if (s.pending === null) {
      s.commandsSinceBase = 0;
      s.payloadBytesSinceBase = 0;
    }
    s.commandsSincePending = 0;
    s.payloadBytesSincePending = 0;
    s.sequence = endSequence;
    s.size = endOffset;
    return 'ok';
  }

  /** Streams the body in pieces of at most `chunkBytes`, hashing as it goes. */
  async #streamBody(
    source: AsyncIterable<Uint8Array>,
    declared: number,
    offset: number
  ): Promise<{ kind: 'ok'; digest: Uint8Array } | { kind: 'source' | 'store' }> {
    const hash = createHash('sha256');
    const chunk = this.#limits.chunkBytes;
    let at = offset;
    let total = 0;
    try {
      for await (const piece of source) {
        if (!(piece instanceof Uint8Array)) return { kind: 'source' };
        if (total + piece.byteLength > declared) return { kind: 'source' };
        for (let p = 0; p < piece.byteLength; p += chunk) {
          // Copy, so a source that reuses its buffer cannot change bytes already hashed. A
          // `Buffer#slice` is a view, so copy explicitly.
          const part = copyBytes(piece.subarray(p, Math.min(piece.byteLength, p + chunk)));
          hash.update(part);
          const r = await this.#region.append(part);
          if (!r.ok || r.offset !== at) return { kind: 'store' };
          at += part.byteLength;
        }
        total += piece.byteLength;
      }
    } catch {
      return { kind: 'source' };
    }
    if (total !== declared) return { kind: 'source' };
    return { kind: 'ok', digest: new Uint8Array(hash.digest()) };
  }
}

function view(c: CheckpointRef): CheckpointState {
  return { revision: c.revision, endSequence: c.endSequence, bodyBytes: c.bodyBytes };
}

function imageOf(image: CheckpointImage): CheckpointImage {
  return { revision: image.revision, declaredBytes: image.declaredBytes, bytes: image.bytes };
}

function isDigest(d: unknown): d is Uint8Array {
  return d instanceof Uint8Array && d.byteLength === DIGEST_BYTES;
}

/**
 * Creates a journal in an empty region: the `open` frame at logical revision 1, then the uploaded
 * workbook streamed as the base checkpoint. The workbook is never held whole in memory.
 */
export async function createJournal(
  region: JournalRegion,
  limits: JournalLimits,
  init: {
    readonly generation: Uint8Array;
    readonly writerToken: number;
    readonly base: { readonly declaredBytes: number; readonly bytes: AsyncIterable<Uint8Array> };
  }
): Promise<JournalResult> {
  if (!checkLimits(limits)) return { ok: false, reason: 'limits' };
  // Read each field once. A `Buffer` generation is copied: its `slice` would be a view.
  const { generation, writerToken } = init;
  const base = imageOf({ revision: 1, ...init.base });
  if (!(generation instanceof Uint8Array) || generation.byteLength !== GENERATION_BYTES) {
    return { ok: false, reason: 'invalid' };
  }
  if (!isPositiveId(writerToken) || !isCount(base.declaredBytes)) {
    return { ok: false, reason: 'invalid' };
  }
  if (region.size !== 0) return { ok: false, reason: 'not-empty' };
  const journal = new Journal(region, limits, {
    generation: copyBytes(generation),
    openEnd: 0,
    revision: 1,
    sequence: 0,
    writerToken,
    receipts: new ReceiptWindow(limits.receiptLimit),
    base: null,
    pending: null,
    baseOrigin: 'upload',
    commandsSinceBase: 0,
    commandsSincePending: 0,
    payloadBytesSinceBase: 0,
    payloadBytesSincePending: 0,
    size: 0,
  });
  const need =
    HEADER_BYTES +
    OPEN_PAYLOAD_BYTES +
    2 * HEADER_BYTES +
    BEGIN_PAYLOAD_BYTES +
    END_FIXED_BYTES +
    base.declaredBytes +
    limits.reserveBytes;
  if (need > region.capacity) return { ok: false, reason: 'capacity' };
  if (!(await journal.writeOpen())) return { ok: false, reason: 'store' };
  const r = await journal.writeBase(base);
  if (r !== 'ok') {
    await region.rewind(0);
    return { ok: false, reason: r };
  }
  return { ok: true, journal };
}

/**
 * Opens a journal after worker loss or a closed journal. Scans every frame, verifies every
 * checkpoint digest and rewinds a torn tail. The limits must be the ones that wrote the journal.
 */
export async function openJournal(
  region: JournalRegion,
  limits: JournalLimits,
  durableBytes = 0
): Promise<JournalResult> {
  if (!checkLimits(limits) || !isCount(durableBytes)) return { ok: false, reason: 'limits' };
  if (region.size < durableBytes) return { ok: false, reason: 'corrupt' };
  if (region.size === 0) return { ok: false, reason: 'empty' };
  const scan = await scanJournal(region, limits);
  if (!scan.ok) return { ok: false, reason: scan.reason };
  // Only a write after the last confirmed sync can be incomplete. Never rewind into
  // an acknowledged command, even when a read during the scan gives a different result.
  if ((scan.tornAt ?? scan.state.size) < durableBytes) return { ok: false, reason: 'corrupt' };
  let torn = 0;
  if (scan.tornAt !== null) {
    torn = region.size - scan.tornAt;
    if (!(await region.rewind(scan.tornAt)) || region.size !== scan.tornAt) {
      return { ok: false, reason: 'store' };
    }
  }
  if (scan.state.base === null) return { ok: false, reason: 'no-base' };
  return { ok: true, journal: new Journal(region, limits, scan.state, torn) };
}
