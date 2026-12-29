/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The durable storage of writable workbook sessions (server task 2.3; design section 2, "Durable
 * edits", and section 6, "Storage"). One journal per session, in its active region, written
 * through the single-writer claim of the residency ledger.
 *
 * - `create` (launch `new`): streams the guarded upload into the empty active region as the base
 *   checkpoint, with the launch number as the first writer token. Gives the whole-journal record
 *   for `adoptInput`.
 * - `restore` (launch `restore` or `recover`): binds the journal again and fences it with the new
 *   launch number, so no writer of an older launch can commit. A restore checks the copied region
 *   against the stored record (revision, length, SHA-256) without a scan; a recovery scans, because
 *   the tail after a worker loss is uncertain, and rewinds a torn tail.
 * - `active`: the journal of the current launch, bound to one reused `openStorage` lease.
 * - `checkpoint` (eviction) and `handoff` (close, expire): the whole journal as one record.
 *   `handoff` only reads: it never claims, rewinds or writes the region, which can be idle storage.
 *
 * State: one entry per session in this instance, no module state. `forget` drops an entry and its
 * lease reference. An entry never outlives its residency record when the owner calls `forget` on a
 * failed new activation, a release and an expiry. Every failure is `null` or `failed`: no
 * storage error is turned into success, and a refused step never leaves a half-bound journal.
 */
import { createHash } from 'node:crypto';
import type {
  CheckpointContext,
  CheckpointOutcome,
  HandoffContext,
  LaunchContext,
} from '../residency/hooks';
import type { RegionAccess } from '../residency/storage-ledger';
import type { JournalRegion } from '../journal/region';
import { HEADER_BYTES } from '../journal/frame';
import { scanJournal } from '../journal/scan';
import {
  type JournalStorage,
  type StorageLimits,
  type WriterLedger,
  createJournalStorage,
  openJournalStorage,
  storageLimits,
} from '../journal/storage';
import type { SupervisorLimits } from './limits';
import type { DurableRecord } from './workbook-io';

import { WriterObservations } from './writer-observations';

interface Entry {
  readonly observations: WriterObservations;
  readonly storage: JournalStorage;
  /** The launch that bound this journal. Older launches get nothing. */
  readonly launch: number;
  /** The 16-byte generation as hex: it never changes over restore and recovery. */
  readonly generation: string;
  /** The reused `openStorage` lease of this launch, or `null` until `active` asks for one. */
  lease: RegionAccess | null;
}

/** Diagnostics only. Numbers, no identity; nothing here drives a decision. */
export interface WriterStorageCounters {
  readonly created: number;
  readonly restored: number;
  readonly recovered: number;
  readonly fences: number;
  readonly leasesOpened: number;
  readonly rebinds: number;
  readonly refused: number;
  readonly handoffs: number;
}

export class WriterStorage {
  readonly #ledger: WriterLedger;
  readonly #limits: StorageLimits;
  readonly #profile: SupervisorLimits['residency'];
  readonly #entries = new Map<number, Entry>();
  #nextWriter = 0;

  observations(session: number): WriterObservations | null {
    return this.#entries.get(session)?.observations ?? null;
  }
  readonly #c = {
    created: 0,
    restored: 0,
    recovered: 0,
    fences: 0,
    leasesOpened: 0,
    rebinds: 0,
    refused: 0,
    handoffs: 0,
  };

  constructor(ledger: WriterLedger, limits: SupervisorLimits) {
    const r = limits.residency;
    const l = storageLimits(r.ioChunkBytes, r.idleStorageBytes);
    // The supervisor limits are checked when they resolve; a chunk that cannot hold a receipt
    // window is a configuration error, not a runtime refusal.
    if (l === null) throw new RangeError('journal limits do not fit the residency profile');
    this.#ledger = ledger;
    this.#limits = l;
    this.#profile = r;
  }

  /**
   * Launch `new`: the journal of a new session. `upload` is the guarded upload (checked, copied,
   * bounded and raced with its abort and deadline by the caller). `null`: nothing was kept, and
   * the region holds no byte of this journal.
   */
  async create(
    context: LaunchContext,
    generation: Uint8Array,
    upload: { readonly declaredBytes: number; readonly bytes: AsyncIterable<Uint8Array> }
  ): Promise<{ storage: JournalStorage; record: DurableRecord } | null> {
    if (context.mode !== 'new' || !this.#roomFor(context.session)) return this.#refuse();
    this.forget(context.session);
    const made = await createJournalStorage(this.#ledger, context.storage, this.#limits, {
      generation,
      writerToken: context.launch,
      upload,
    });
    if (!made.ok) return this.#refuse();
    const record = await this.#record(made.storage);
    if (record === null || context.storage.revoked) return this.#refuse();
    this.#entries.set(context.session, {
      storage: made.storage,
      observations: new WriterObservations(
        ++this.#nextWriter,
        made.storage.limits.journal.receiptLimit
      ),
      launch: context.launch,
      generation: made.storage.replayInfo().generation,
      lease: null,
    });
    this.#c.created++;
    return { storage: made.storage, record };
  }

  /**
   * Launch `restore` or `recover`. Replaces the entry of the session with the journal of this
   * launch, fenced with its launch number. `null`: the launch must fail; the durable state stays
   * where residency keeps it.
   */
  async restore(
    context: LaunchContext
  ): Promise<{ storage: JournalStorage; record: DurableRecord } | null> {
    if (context.mode === 'new') return this.#refuse();
    const old = this.#entries.get(context.session);
    const storage =
      context.mode === 'restore'
        ? await this.#restored(context, old)
        : await this.#recovered(context, old);
    if (storage === null) return this.#refuse();
    const info = storage.replayInfo();
    // The generation never changes over restore and recovery.
    if (old !== undefined && old.generation !== info.generation) return this.#refuse();
    // The new launch fences every older writer, durably, before any edit.
    if (!(context.launch > info.writerToken) || (old && context.launch <= old.launch))
      return this.#refuse();
    // A recovery uses the active bytes in place. If no command can fit, spending
    // the last bytes on a fence for each failed launch can strand the only copy.
    // Grant no writer on that lease. Replay, existing receipts and saves remain available.
    if (!storage.replayOnly && !(context.mode === 'recover' && storage.keepForReplay())) {
      const fenced = await storage.journal.fence(context.launch);
      if (fenced.kind !== 'durable') return this.#refuse();
      this.#c.fences++;
    }
    const record = await this.#record(storage);
    if (record === null) return this.#refuse();
    // A restore of a known journal keeps the same object: only a replaced one drops its lease.
    if (old !== undefined && old.storage !== storage) old.storage.unbind();
    this.#entries.set(context.session, {
      storage,
      launch: context.launch,
      generation: info.generation,
      observations:
        old?.observations ??
        new WriterObservations(++this.#nextWriter, storage.limits.journal.receiptLimit),
      lease: null,
    });
    if (context.mode === 'restore') this.#c.restored++;
    else this.#c.recovered++;
    return { storage, record };
  }

  /**
   * The journal of `launch`, writable now. Reuses one lease per launch: `open` (the residency
   * `openStorage` of the session) runs only when the journal holds no live lease. `null`: an older
   * launch, no lease, a closed journal (after `unknown`, end the worker and recover), or a lease
   * that does not prove the journal's region.
   */
  async active(
    session: number,
    launch: number,
    open: () => RegionAccess | null
  ): Promise<JournalStorage | null> {
    const entry = this.#entries.get(session);
    if (entry === undefined || entry.launch !== launch) return this.#refuse();
    const { storage } = entry;
    if (storage.journal.state.closed) return this.#refuse();
    if (storage.writable() || (storage.replayOnly && storage.bound)) return storage;
    let lease = entry.lease;
    if (lease === null || lease.revoked) {
      lease = open();
      if (lease === null) return this.#refuse();
      this.#c.leasesOpened++;
      // Kept even when the bind fails below, so a retry does not take another lease.
      entry.lease = lease;
    }
    const bound = await storage.rebind(lease);
    // The entry can have changed while the bind read the region.
    if (this.#entries.get(session) !== entry) return this.#refuse();
    if (!bound.ok) return this.#refuse();
    this.#c.rebinds++;
    return storage;
  }

  /** The eviction checkpoint: the whole journal of the current launch, through the hook lease. */
  async checkpoint(context: CheckpointContext): Promise<CheckpointOutcome> {
    const entry = this.#entries.get(context.session);
    if (entry === undefined || entry.launch !== context.launch) return this.#failed();
    // The hook lease replaces the cached one; residency revoked that one at the eviction start.
    entry.lease = null;
    if (!(await entry.storage.rebind(context.storage)).ok) return this.#failed();
    // A restore always appends one fence frame before admitting work. Keep the
    // resident session if the verified idle copy could not admit that launch.
    const available = Math.min(
      context.limitBytes,
      this.#limits.idleLimitBytes,
      this.#profile.activeStorageBytes
    );
    const out = await entry.storage.checkpointOutcome(available - HEADER_BYTES);
    return out.kind === 'durable' ? out : this.#failed();
  }

  /**
   * The durable state for a handoff, read from the region that holds it now (active or idle).
   * Reads only: a scan of every frame and one digest pass. It takes the bytes that the region
   * holds, not the journal object, so an `unknown` tail that became durable is included and a
   * torn tail is left out. The revision is the one of the last durable frame.
   */
  async handoff(context: HandoffContext): Promise<CheckpointOutcome> {
    const region = readOnly(context.storage);
    const scan = await scanJournal(region, this.#limits.journal);
    if (!scan.ok || scan.state.base === null) return this.#failed();
    const end = scan.tornAt ?? scan.state.size;
    const entry = this.#entries.get(context.session);
    if (
      entry !== undefined &&
      entry.generation !== Buffer.from(scan.state.generation).toString('hex')
    )
      return this.#failed();
    // A failed restore discards the active copy, including its new fence. The idle
    // checkpoint remains authoritative until a launch succeeds. For active storage
    // the most recent sync can be newer than the residency checkpoint.
    const idle = context.storage.kind === 'idle';
    const record = context.checkpoint;
    const prefix = idle
      ? record && { bytes: record.extent.length, sha256: record.sha256 }
      : durablePrefix(entry);
    if (!prefix) return this.#failed();
    if (
      idle &&
      (!record ||
        record.extent.offset !== 0 ||
        prefix.bytes !== end ||
        scan.state.revision !== record.revision ||
        scan.state.base.revision !== record.replayBoundary)
    )
      return this.#failed();
    const sha256 = await digestOf(context.storage, end, this.#limits.journal.chunkBytes, prefix);
    if (sha256 === null || context.storage.size < end) return this.#failed();
    this.#c.handoffs++;
    return {
      kind: 'durable',
      revision: scan.state.revision,
      replayBoundary: scan.state.base.revision,
      extent: { offset: 0, length: end },
      sha256,
    };
  }

  /** Drops the entry of the session and its lease reference. The owner revokes leases. */
  forget(session: number): void {
    const entry = this.#entries.get(session);
    if (entry === undefined) return;
    this.#entries.delete(session);
    entry.lease = null;
    entry.storage.unbind();
  }

  counters(): WriterStorageCounters {
    return { ...this.#c };
  }

  /** A whole-journal record, sealed until `active` binds a lease. */
  async #record(storage: JournalStorage): Promise<DurableRecord | null> {
    const out = await storage.checkpointOutcome(this.#profile.idleStorageBytes);
    return out.kind === 'durable' ? out : null;
  }

  /** Idle restore: the copied region must be exactly the stored record. No scan when known. */
  async #restored(context: LaunchContext, old: Entry | undefined): Promise<JournalStorage | null> {
    const record = context.checkpoint;
    if (
      record === null ||
      record.extent.offset !== 0 ||
      record.extent.length !== context.storage.size
    )
      return null;
    if (old !== undefined) {
      const s = old.storage;
      const info = s.replayInfo();
      if (record.revision !== info.revision || record.replayBoundary !== info.base.revision)
        return null;
      if (!s.journal.state.closed && info.durableBytes === record.extent.length) {
        const bound = await s.rebindRestored(context.storage, record);
        return bound.ok ? s : null;
      }
    }
    // A failed launch may have fenced only the discarded active copy. Reopen the
    // verified idle bytes, as for a new registry. Confirm the whole record below.
    const opened = await openJournalStorage(
      this.#ledger,
      context.storage,
      this.#limits,
      record.extent.length
    );
    if (!opened.ok) return null;
    const s = opened.storage;
    const info = s.replayInfo();
    const same =
      s.durableDigest() === record.sha256 &&
      info.durableBytes === record.extent.length &&
      info.revision === record.revision &&
      info.base.revision === record.replayBoundary;
    if (!same) {
      s.unbind();
      return null;
    }
    return s;
  }

  /**
   * Recovery after a worker loss: the tail is uncertain, so scan, rewind a torn tail and take the
   * writer claim over. Residency revoked every lease of the lost launch, so no live lease holds
   * the claim; one that does makes the recovery fail, never write beside it.
   */
  async #recovered(context: LaunchContext, old: Entry | undefined): Promise<JournalStorage | null> {
    // Verify every previously synced byte before taking a claim or rewinding a
    // partial append. A valid frame checksum alone cannot prove receipt identity.
    const prefix = durablePrefix(old);
    if (
      !prefix ||
      !(await digestOf(context.storage, prefix.bytes, this.#limits.journal.chunkBytes, prefix))
    )
      return null;
    const opened = await openJournalStorage(
      this.#ledger,
      context.storage,
      this.#limits,
      prefix.bytes
    );
    return opened.ok ? opened.storage : null;
  }

  /** At most one entry per residency session record. */
  #roomFor(session: number): boolean {
    const max = this.#profile.activeSessions + this.#profile.idleSessions;
    return this.#entries.has(session) || this.#entries.size < max;
  }

  #refuse(): null {
    this.#c.refused++;
    return null;
  }

  #failed(): CheckpointOutcome {
    this.#c.refused++;
    return { kind: 'failed' };
  }
}

/** A journal region that only reads. A write, a sync or a rewind fails. */
function readOnly(access: RegionAccess): JournalRegion {
  return {
    get capacity() {
      return access.capacity;
    },
    get size() {
      return access.size;
    },
    append: async () => ({ ok: false }) as const,
    read: async (offset, length) => {
      const r = await access.read(offset, length);
      return r.ok ? r.value : null;
    },
    sync: async () => false,
    rewind: async () => false,
  };
}

interface DurablePrefix {
  readonly bytes: number;
  readonly sha256: string;
}

function durablePrefix(entry: Entry | undefined): DurablePrefix | null {
  const sha256 = entry?.storage.durableDigest();
  if (!entry || !sha256) return null;
  return { bytes: entry.storage.replayInfo().durableBytes, sha256 };
}

/** Verify the known prefix and hash the full extent in one bounded pass. */
async function digestOf(
  access: RegionAccess,
  length: number,
  chunkBytes: number,
  prefix: DurablePrefix
): Promise<string | null> {
  if (
    !Number.isSafeInteger(prefix.bytes) ||
    prefix.bytes <= 0 ||
    prefix.bytes > length ||
    length > access.size
  )
    return null;
  const hash = createHash('sha256');
  for (let at = 0; at < length;) {
    const limit = at < prefix.bytes ? prefix.bytes : length;
    const n = Math.min(chunkBytes, limit - at);
    const r = await access.read(at, n);
    if (!r.ok || r.value.byteLength !== n) return null;
    hash.update(r.value);
    at += n;
    if (at === prefix.bytes && hash.copy().digest('hex') !== prefix.sha256) return null;
  }
  return hash.digest('hex');
}
