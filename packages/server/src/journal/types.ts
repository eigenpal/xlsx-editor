/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Public types of the supervisor durable journal (design section 2, "Durable edits", and
// section 6, "Storage"). The journal never decodes a workbook or a command: a command payload is
// opaque bytes that the worker serializes. Every reason is a fixed union. No result carries a
// document identity or document bytes apart from the replay items that the owner asked for.

/** Bounds of one journal. Trusted configuration only; nothing here comes from a workbook. */
export interface JournalLimits {
  /** Every append and every read is at most this many bytes. Equal to the residency I/O chunk. */
  readonly chunkBytes: number;
  /** The largest opaque command payload. */
  readonly maxPayloadBytes: number;
  /** The most receipts that the window keeps. At most 1,024. */
  readonly receiptLimit: number;
  /**
   * Bytes that a command or a checkpoint must leave free, so that a fence and a promotion can
   * always be written.
   */
  readonly reserveBytes: number;
}

/** Why a journal cannot be created, opened or compacted. Nothing was changed in a valid journal. */
export type JournalOpenRefusal =
  | 'limits'
  | 'invalid'
  | 'not-empty'
  | 'empty'
  | 'capacity'
  | 'source'
  | 'store'
  | 'read'
  | 'corrupt'
  | 'digest'
  | 'no-base'
  | 'verify'
  | 'closed'
  | 'busy';

export type CommitRefusal =
  | 'closed'
  /** The journal storage holds no lease, or a whole-journal checkpoint sealed it. Nothing written. */
  | 'unbound'
  | 'busy'
  | 'invalid'
  | 'stale-writer'
  | 'unfenced'
  | 'conflict'
  | 'expired'
  | 'revision'
  | 'too-large'
  | 'capacity';

export type ControlRefusal =
  | 'closed'
  | 'unbound'
  | 'busy'
  | 'invalid'
  | 'stale-writer'
  | 'revision'
  | 'capacity'
  | 'source'
  | 'no-pending'
  | 'retained'
  /** The verifier did not answer `true` for the replay of the candidate. Nothing written. */
  | 'unverified';

export type ReceiptLookup =
  | { readonly kind: 'new' }
  | { readonly kind: 'duplicate'; readonly revision: number }
  | { readonly kind: 'conflict' }
  | { readonly kind: 'expired' }
  | { readonly kind: 'closed' };

export type CommitOutcome =
  /** The frame, the request id and the digest are synced together. */
  | { readonly kind: 'durable'; readonly revision: number; readonly sequence: number }
  /** The same request id and digest are durable already. Nothing was written. */
  | { readonly kind: 'duplicate'; readonly revision: number }
  /** Nothing was written. */
  | { readonly kind: 'refused'; readonly reason: CommitRefusal }
  /**
   * Bytes may be durable. The journal is closed. End the worker, reopen the journal, and let the
   * client retry with the same request id.
   */
  | { readonly kind: 'unknown' };

export type AppendOutcome =
  | { readonly kind: 'durable'; readonly sequence: number }
  | { readonly kind: 'refused'; readonly reason: ControlRefusal }
  | { readonly kind: 'unknown' };

export type AdmitResult = 'ok' | 'closed' | 'unbound' | 'too-large' | 'capacity';

export type ReplayItem =
  /** One piece of the base checkpoint body, at most `chunkBytes`. */
  | { readonly kind: 'base'; readonly revision: number; readonly bytes: Uint8Array }
  | {
      readonly kind: 'command';
      readonly sequence: number;
      readonly revision: number;
      readonly requestId: number;
      readonly payload: Uint8Array;
    }
  /** The replay stopped. The items before it are not a complete state. */
  | { readonly kind: 'failed'; readonly reason: 'closed' | 'read' | 'corrupt' | 'digest' };

/** A complete checkpoint: numbers only. */
export interface CheckpointState {
  readonly revision: number;
  /** The sequence of its `checkpoint-end` frame. Commands after it replay on top of it. */
  readonly endSequence: number;
  readonly bodyBytes: number;
}

/** A snapshot of the journal. Numbers only. */
export interface JournalState {
  readonly revision: number;
  /** The sequence of the last durable frame. */
  readonly sequence: number;
  readonly writerToken: number;
  readonly bytes: number;
  readonly capacity: number;
  readonly base: CheckpointState;
  readonly pending: CheckpointState | null;
  readonly receipts: number;
  readonly closed: boolean;
}

/** Operation counts for diagnostics. They never drive a decision. */
export interface JournalCounters {
  readonly commits: number;
  readonly duplicates: number;
  readonly refusals: number;
  readonly unknown: number;
  readonly checkpoints: number;
  readonly promotions: number;
  readonly fences: number;
  readonly tornBytes: number;
}

/** A checkpoint image: the core package bytes at one logical revision, streamed in pieces. */
export interface CheckpointImage {
  readonly revision: number;
  readonly declaredBytes: number;
  readonly bytes: AsyncIterable<Uint8Array>;
}

/**
 * One read-only replay that a verifier can run: a base checkpoint and every command after it.
 * Numbers only, apart from the replay itself.
 */
export interface ReplayPlan {
  /** `upload`: the base body is the uploaded workbook. `promoted`: a checkpoint of the owner. */
  readonly origin: 'upload' | 'promoted';
  readonly base: CheckpointState;
  /** The command frames after the base. */
  readonly commands: number;
  /** The bytes that the replay reads: the base body and every frame after the base. */
  readonly bytes: number;
  /**
   * The replay, in pieces of at most `chunkBytes`. It runs once, and only until the verifier
   * answers: a second call, or a read after the answer, gives `failed` with `closed`.
   */
  replay(): AsyncIterable<ReplayItem>;
}

/**
 * What a verifier checks before an irreversible change of the replay base: a promotion, or the
 * retirement of the source of a compaction. The source stays authoritative until the verifier
 * answers `true`. The journal is busy while the verifier runs, so the state cannot change.
 */
export interface ReplayCandidate {
  readonly purpose: 'promote' | 'compact';
  /** The revision and the last sequence that both replays must reach. */
  readonly revision: number;
  readonly sequence: number;
  /** The authoritative replay: the current base and the commands after it. */
  readonly source: ReplayPlan;
  /** The replay that replaces the source when the verifier answers `true`. */
  readonly candidate: ReplayPlan;
}

/**
 * The owner's replay check. It must replay the candidate in an isolated worker under the worker
 * memory, time and input limits, never in the journal and never with unbounded memory, and refuse
 * a plan above those limits before it reads. It answers `true` only when the candidate replay
 * opens at `revision` with the same state as the source replay. The journal accepts only the
 * value `true`: any other value, a rejection or a throw refuses the change.
 */
export type ReplayVerifier = (candidate: ReplayCandidate) => Promise<boolean>;

export interface CommandRecord {
  /** Positive, unique per session for a new command. A retry reuses it. */
  readonly requestId: number;
  /** 32 bytes: the SHA-256 of the canonical command. */
  readonly contentDigest: Uint8Array;
  /** The current revision for a no-op, else the current revision + 1. */
  readonly revision: number;
  readonly writerToken: number;
  /** Opaque, serialized by the worker. */
  readonly payload: Uint8Array;
}

export interface DurableJournal {
  readonly state: JournalState;
  /** A copy of the 16-byte open generation. */
  generation(): Uint8Array;
  lookup(requestId: number, contentDigest: Uint8Array): ReceiptLookup;
  admit(payloadBytes: number): AdmitResult;
  commit(command: CommandRecord): Promise<CommitOutcome>;
  fence(writerToken: number): Promise<AppendOutcome>;
  checkpoint(image: CheckpointImage): Promise<AppendOutcome>;
  /**
   * Promotes the pending checkpoint. `verify` must replay it with the commands after it before
   * the promotion frame is written.
   */
  promote(retainedSince: number | null, verify: ReplayVerifier): Promise<AppendOutcome>;
  replay(): AsyncIterable<ReplayItem>;
  counters(): JournalCounters;
}

export type JournalResult =
  | { readonly ok: true; readonly journal: DurableJournal }
  | { readonly ok: false; readonly reason: JournalOpenRefusal };

export const isPositiveId = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n > 0;

export const isCount = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n >= 0;
