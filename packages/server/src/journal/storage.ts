/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor journal over residency storage (design section 2, "Durable edits", and section 6,
// "Storage"). It binds one durable journal to the active region of a session through scoped
// leases. A lease of the same region replaces the last one without a scan: the writer claim of
// the ledger proves that no other copy wrote since, and two bounded reads prove the bytes. The
// whole journal is one residency checkpoint, so eviction moves every frame, command and receipt.
import type { CheckpointOutcome, CheckpointRecord } from '../residency/hooks.ts';
import type { RegionAccess } from '../residency/storage-ledger.ts';
import { compactJournal } from './compact.ts';
import { sameBytes } from './frame.ts';
import { createJournal, Journal, openJournal } from './journal.ts';
import { HEAD_BYTES, LeaseRegion, TAIL_BYTES, type WriterLedger } from './lease-region.ts';
import { checkLimits, journalLimits } from './limits.ts';
import {
  type AdmitResult,
  type AppendOutcome,
  type CheckpointImage,
  type CommandRecord,
  type CommitOutcome,
  type DurableJournal,
  isPositiveId,
  type JournalCounters,
  type JournalLimits,
  type JournalOpenRefusal,
  type JournalState,
  type ReceiptLookup,
  type ReplayItem,
  type ReplayVerifier,
} from './types.ts';

export type { WriterLedger } from './lease-region.ts';

export interface StorageLimits {
  readonly journal: JournalLimits;
  /** The idle region size. The whole journal must fit it, so eviction can always move it. */
  readonly idleLimitBytes: number;
}

export type StorageRefusal = JournalOpenRefusal | 'claimed';

export type StorageResult =
  | { readonly ok: true; readonly storage: JournalStorage }
  | { readonly ok: false; readonly reason: StorageRefusal };

export type BindOutcome =
  | { readonly ok: true; readonly claim: number }
  | {
      readonly ok: false;
      readonly reason: 'claimed' | 'stale' | 'revoked' | 'mismatch' | 'busy' | 'closed' | 'read';
    };

/** Bounded replay metadata. Numbers and one hex string only. */
export interface ReplayInfo {
  /** The 16-byte open generation as 32 lowercase hex digits. */
  readonly generation: string;
  readonly revision: number;
  readonly sequence: number;
  readonly writerToken: number;
  readonly durableBytes: number;
  readonly base: {
    readonly revision: number;
    readonly bodyBytes: number;
    readonly endSequence: number;
    /** `upload`: the guarded upload. `promoted`: a worker checkpoint that a promotion made the base. */
    readonly origin: 'upload' | 'promoted';
  };
  readonly pending: {
    readonly revision: number;
    readonly bodyBytes: number;
    readonly endSequence: number;
  } | null;
  /**
   * What a replay gives after the base body: command frames, their payload bytes (the records
   * that the open stream carries) and the journal bytes that it reads.
   */
  readonly replay: {
    readonly commands: number;
    readonly payloadBytes: number;
    readonly bytes: number;
  };
}

/** Limits for one residency profile: its I/O chunk and its idle region size. */
export function storageLimits(
  chunkBytes: number,
  idleLimitBytes: number,
  lower: Partial<JournalLimits> = {}
): StorageLimits | null {
  const journal = journalLimits(chunkBytes, lower);
  if (journal === null || !isPositiveId(idleLimitBytes)) return null;
  return { journal, idleLimitBytes };
}

const validLimits = (l: StorageLimits) =>
  typeof l === 'object' && l !== null && checkLimits(l.journal) && isPositiveId(l.idleLimitBytes);

/**
 * Creates the journal of a new session in its empty active region: claims the writer role, writes
 * the `open` frame (logical revision 1, the 16-byte generation, the writer token) and streams the
 * guarded upload as the base checkpoint. The upload keeps its own deadline: a throw is `source`.
 */
export async function createJournalStorage(
  ledger: WriterLedger,
  access: RegionAccess,
  limits: StorageLimits,
  init: {
    readonly generation: Uint8Array;
    readonly writerToken: number;
    readonly upload: {
      readonly declaredBytes: number;
      readonly bytes: AsyncIterable<Uint8Array>;
    };
  }
): Promise<StorageResult> {
  if (!validLimits(limits)) return { ok: false, reason: 'limits' };
  if (access.size !== 0) return { ok: false, reason: 'not-empty' };
  const region = new LeaseRegion(ledger, limits.idleLimitBytes);
  const claim = region.claimFor(access, null);
  if (typeof claim !== 'number')
    return { ok: false, reason: claim === 'claimed' ? 'claimed' : 'invalid' };
  region.use(access, claim);
  const made = await createJournal(region, limits.journal, {
    generation: init.generation,
    writerToken: init.writerToken,
    base: init.upload,
  });
  if (!made.ok) return made;
  return { ok: true, storage: new JournalStorage(region, made.journal as Journal, limits) };
}

/**
 * Opens the journal in a durable active region after a worker loss, a restore or an `unknown`
 * outcome. Takes the writer claim over, so every older copy becomes stale; refused while another
 * live lease holds the claim. Scans every frame, rewinds a torn tail and rebuilds the digest.
 */
export async function openJournalStorage(
  ledger: WriterLedger,
  access: RegionAccess,
  limits: StorageLimits,
  durableBytes = 0
): Promise<StorageResult> {
  if (!validLimits(limits)) return { ok: false, reason: 'limits' };
  const region = new LeaseRegion(ledger, limits.idleLimitBytes);
  const claim = region.claimFor(access, null);
  if (typeof claim !== 'number')
    return { ok: false, reason: claim === 'claimed' ? 'claimed' : 'invalid' };
  region.use(access, claim);
  const opened = await openJournal(region, limits.journal, durableBytes);
  if (!opened.ok) return opened;
  if (!(await region.rehash(limits.journal.chunkBytes))) return { ok: false, reason: 'read' };
  return { ok: true, storage: new JournalStorage(region, opened.journal as Journal, limits) };
}

/**
 * Compacts into an empty region of a new lease: the open frame, the base and every later frame
 * move, so receipts and the fence survive. Only a copy that the scan and `verify` verify retires
 * the source storage. If verification declines a claimed destination, revoke
 * that lease before retrying with a fresh lease of an empty region.
 */
export async function compactStorage(
  source: JournalStorage,
  ledger: WriterLedger,
  access: RegionAccess,
  verify: ReplayVerifier
): Promise<StorageResult> {
  // An invalid request must leave the empty destination available for a retry.
  if (typeof verify !== 'function') return { ok: false, reason: 'invalid' };
  const inner = source.inner();
  if (inner === null) return { ok: false, reason: 'busy' };
  const limits = source.limits;
  const region = new LeaseRegion(ledger, limits.idleLimitBytes);
  const claim = region.claimFor(access, null);
  if (typeof claim !== 'number')
    return { ok: false, reason: claim === 'claimed' ? 'claimed' : 'invalid' };
  region.use(access, claim);
  // Counted as a write of the source, so no rebind swaps its lease while the copy reads it. A
  // revoked source lease or a changed target refuses the copy in its last synchronous step, which
  // also closes the source journal: after it, every write of the source is refused `closed`.
  const moved = await source.track(() => compactJournal(inner, region, verify));
  if (!moved.ok) return moved;
  source.retire();
  return { ok: true, storage: new JournalStorage(region, moved.journal as Journal, limits) };
}

export class JournalStorage {
  readonly limits: StorageLimits;
  /** Writes through this facade are refused `unbound` while no lease is bound or after a seal. */
  readonly journal: DurableJournal;
  readonly #region: LeaseRegion;
  readonly #inner: Journal;
  #sealed = false;
  #retired = false;
  #replayOnly = false;
  #ops = 0;

  /** @internal Use `createJournalStorage`, `openJournalStorage` or `compactStorage`. */
  constructor(region: LeaseRegion, inner: Journal, limits: StorageLimits) {
    this.#region = region;
    this.#inner = inner;
    this.limits = limits;
    this.journal = new GatedJournal(this, inner);
  }

  get bound(): boolean {
    return this.#region.bound && !this.#retired;
  }

  /** Rebinding a lease cannot make a full journal writable again. */
  get replayOnly(): boolean {
    return this.#replayOnly;
  }

  /** Permit only reads when recovery has no space for another command. */
  keepForReplay(): boolean {
    if (!this.writable() || this.#ops !== 0 || this.#inner.admit(0) !== 'capacity') return false;
    this.#replayOnly = true;
    return true;
  }

  /** @internal True when a write may start now. */
  writable(): boolean {
    return this.bound && !this.#sealed && !this.#replayOnly;
  }

  /**
   * @internal Whether `launch` can still read the durable revision for a save. A writable journal
   * carries the fence of its launch. A replay-only journal has no room for a fence: it keeps the
   * token of an older launch, and it accepts no write that could move the revision.
   */
  readableBy(launch: number): boolean {
    const { closed, writerToken } = this.#inner.state;
    if (closed || !this.bound) return false;
    return this.#replayOnly ? writerToken < launch : !this.#sealed && writerToken === launch;
  }

  /** @internal Counts a write that runs, so a rebind cannot swap the lease under it. */
  async track<T>(run: () => Promise<T>): Promise<T> {
    this.#ops++;
    try {
      return await run();
    } finally {
      this.#ops--;
    }
  }

  /** @internal The journal for a compaction, while nothing runs. */
  inner(): Journal | null {
    return this.#ops > 0 || !this.writable() ? null : this.#inner;
  }

  /** @internal After a verified compaction: the copy is the journal now. */
  retire(): void {
    this.#retired = true;
    this.#region.unbind();
  }

  /**
   * Binds a new lease of the same region. No scan: the ledger claim must follow the last claim of
   * this copy, and the size, the `open` frame and the last durable bytes must be equal.
   */
  rebind(access: RegionAccess): Promise<BindOutcome> {
    return this.#bind(access, this.#region.claim);
  }

  /**
   * Binds a region that residency restored from idle storage. The record must name the whole
   * journal and carry its rolling digest; the region must be unclaimed since its reservation.
   */
  rebindRestored(access: RegionAccess, record: CheckpointRecord): Promise<BindOutcome> {
    const synced = this.#region.synced;
    if (record.extent.offset !== 0 || record.extent.length !== synced) {
      return Promise.resolve({ ok: false, reason: 'mismatch' });
    }
    if (record.sha256 !== this.#region.digest())
      return Promise.resolve({ ok: false, reason: 'mismatch' });
    return this.#bind(access, 0);
  }

  /** Forgets the lease. The owner revokes it. */
  unbind(): void {
    this.#region.unbind();
  }

  /** Lowercase hex SHA-256 of the durable journal bytes, or `null` while it is stale. */
  durableDigest(): string | null {
    // A sync can finish one turn before the journal publishes its receipt.
    if (this.#region.synced !== this.#inner.state.bytes) return null;
    return this.#region.digest();
  }

  /**
   * The residency checkpoint of the whole journal: extent {0, durable bytes}, the rolling digest,
   * the revision and the base revision as replay boundary. Writes no byte. Seals the journal until
   * the next bind, so the extent stays the state that eviction moves.
   */
  async checkpointOutcome(limitBytes: number): Promise<CheckpointOutcome> {
    const failed = { kind: 'failed' } as const;
    const state = this.#inner.state;
    const size = this.#region.synced;
    const sha256 = this.#region.digest();
    if (!this.bound || this.#ops > 0 || state.closed || sha256 === null) return failed;
    if (size !== state.bytes || this.#region.size !== size || size > limitBytes) return failed;
    this.#sealed = true;
    if (!(await this.#region.sync()) || this.#region.synced !== size) return failed;
    return {
      kind: 'durable',
      revision: state.revision,
      replayBoundary: state.base.revision,
      extent: { offset: 0, length: size },
      sha256,
    };
  }

  replayInfo(): ReplayInfo {
    const s = this.#inner.state;
    const stats = this.#inner.replayStats();
    return {
      generation: Buffer.from(this.#inner.generation()).toString('hex'),
      revision: s.revision,
      sequence: s.sequence,
      writerToken: s.writerToken,
      durableBytes: s.bytes,
      base: { ...s.base, origin: stats.origin },
      pending: s.pending === null ? null : { ...s.pending },
      replay: { commands: stats.commands, payloadBytes: stats.payloadBytes, bytes: stats.bytes },
    };
  }

  async #bind(access: RegionAccess, expected: number): Promise<BindOutcome> {
    if (this.#retired || this.#inner.state.closed) return { ok: false, reason: 'closed' };
    if (this.#ops > 0) return { ok: false, reason: 'busy' };
    const region = this.#region;
    const size = region.synced;
    if (access.revoked) return { ok: false, reason: 'revoked' };
    if (access.size !== size || region.stale) return { ok: false, reason: 'mismatch' };
    // Two bounded reads, before the claim: the `open` frame and the last durable bytes.
    const want = region.expected();
    const head = await access.read(0, Math.min(HEAD_BYTES, size));
    if (!head.ok) return { ok: false, reason: 'read' };
    // The next read may reuse the same buffer.
    if (!sameBytes(head.value, want.head)) return { ok: false, reason: 'mismatch' };
    const tail = await access.read(size - want.tail.byteLength, want.tail.byteLength);
    if (!tail.ok) return { ok: false, reason: 'read' };
    if (!sameBytes(tail.value, want.tail)) return { ok: false, reason: 'mismatch' };
    if (want.tail.byteLength !== Math.min(TAIL_BYTES, size))
      return { ok: false, reason: 'mismatch' };
    if (this.#ops > 0) return { ok: false, reason: 'busy' };
    const claim = region.claimFor(access, expected);
    if (typeof claim !== 'number') return { ok: false, reason: claim };
    // An append that another handle started before the claim has moved the cursor already.
    if (access.size !== size) return { ok: false, reason: 'mismatch' };
    region.use(access, claim);
    this.#sealed = false;
    return { ok: true, claim };
  }
}

/** The journal as the owner sees it: every write needs a bound, unsealed lease. */
class GatedJournal implements DurableJournal {
  readonly #owner: JournalStorage;
  readonly #inner: Journal;

  constructor(owner: JournalStorage, inner: Journal) {
    this.#owner = owner;
    this.#inner = inner;
  }

  get state(): JournalState {
    return this.#inner.state;
  }

  generation(): Uint8Array {
    return this.#inner.generation();
  }

  counters(): JournalCounters {
    return this.#inner.counters();
  }

  lookup(requestId: number, contentDigest: Uint8Array): ReceiptLookup {
    return this.#inner.lookup(requestId, contentDigest);
  }

  admit(payloadBytes: number): AdmitResult {
    return this.#owner.writable() ? this.#inner.admit(payloadBytes) : 'unbound';
  }

  commit(command: CommandRecord): Promise<CommitOutcome> {
    if (!this.#owner.writable()) return Promise.resolve({ kind: 'refused', reason: 'unbound' });
    return this.#owner.track(() => this.#inner.commit(command));
  }

  fence(writerToken: number): Promise<AppendOutcome> {
    if (!this.#owner.writable()) return Promise.resolve({ kind: 'refused', reason: 'unbound' });
    return this.#owner.track(() => this.#inner.fence(writerToken));
  }

  checkpoint(image: CheckpointImage): Promise<AppendOutcome> {
    if (!this.#owner.writable()) return Promise.resolve({ kind: 'refused', reason: 'unbound' });
    return this.#owner.track(() => this.#inner.checkpoint(image));
  }

  promote(retainedSince: number | null, verify: ReplayVerifier): Promise<AppendOutcome> {
    if (!this.#owner.writable()) return Promise.resolve({ kind: 'refused', reason: 'unbound' });
    return this.#owner.track(() => this.#inner.promote(retainedSince, verify));
  }

  replay(): AsyncIterable<ReplayItem> {
    return this.#inner.replay();
  }
}
