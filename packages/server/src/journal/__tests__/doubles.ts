/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test doubles for the journal: an in-memory region with bounded fault controls, and synthetic
// byte sources. Every region is at most 64 KiB, so no test can allocate a large buffer.
import { createHash } from 'node:crypto';
import { expect } from 'bun:test';
import { journalLimits } from '../limits.ts';
import type { JournalRegion } from '../region.ts';
import type {
  DurableJournal,
  JournalLimits,
  JournalResult,
  ReplayCandidate,
  ReplayItem,
  ReplayVerifier,
} from '../types.ts';

export const MAX_TEST_REGION = 64 * 1024;

export class MemoryJournalRegion implements JournalRegion {
  readonly capacity: number;
  readonly bytes: Uint8Array;
  size = 0;
  /** The size at the last successful sync. */
  synced = 0;
  /** Fault controls. */
  failAppendIn = -1;
  failSyncIn = -1;
  failRewind = false;
  failReads = false;
  /** Observations. */
  appends = 0;
  syncs = 0;
  rewinds = 0;
  largestIo = 0;

  constructor(capacity: number, bytes?: Uint8Array) {
    if (capacity > MAX_TEST_REGION) throw new RangeError('test region too large');
    this.capacity = capacity;
    this.bytes = new Uint8Array(capacity);
    if (bytes !== undefined) {
      this.bytes.set(bytes);
      this.size = bytes.byteLength;
      this.synced = bytes.byteLength;
    }
  }

  async append(data: Uint8Array) {
    this.largestIo = Math.max(this.largestIo, data.byteLength);
    if (data.byteLength > this.capacity - this.size) return { ok: false } as const;
    const offset = this.size;
    if (this.failAppendIn === 0) {
      // A torn write: half of the bytes land and the cursor moves, as in the residency ledger.
      this.failAppendIn = -1;
      this.bytes.set(data.subarray(0, data.byteLength >> 1), offset);
      this.size += data.byteLength;
      return { ok: false } as const;
    }
    if (this.failAppendIn > 0) this.failAppendIn--;
    this.bytes.set(data, offset);
    this.size += data.byteLength;
    this.appends++;
    return { ok: true, offset } as const;
  }

  async read(offset: number, length: number) {
    this.largestIo = Math.max(this.largestIo, length);
    if (this.failReads || offset < 0 || offset + length > this.size) return null;
    return this.bytes.slice(offset, offset + length);
  }

  async sync() {
    if (this.failSyncIn === 0) {
      this.failSyncIn = -1;
      return false;
    }
    if (this.failSyncIn > 0) this.failSyncIn--;
    this.syncs++;
    this.synced = this.size;
    return true;
  }

  async rewind(size: number) {
    this.rewinds++;
    if (this.failRewind || size > this.size) return false;
    this.bytes.fill(0, size, this.size);
    this.size = size;
    this.synced = Math.min(this.synced, size);
    return true;
  }

  /** The region after a process crash: every written byte survives (the worst case for `unknown`). */
  crashKeepAll(): MemoryJournalRegion {
    return new MemoryJournalRegion(this.capacity, this.bytes.slice(0, this.size));
  }

  /** The region after a crash that drops the bytes after `size`. */
  crashAt(size: number): MemoryJournalRegion {
    return new MemoryJournalRegion(this.capacity, this.bytes.slice(0, size));
  }
}

export function limits(chunkBytes = 512, lower: Partial<JournalLimits> = {}): JournalLimits {
  const l = journalLimits(chunkBytes, { receiptLimit: 4, ...lower });
  if (l === null) throw new Error('test limits');
  return l;
}

/** Deterministic synthetic bytes. */
export function bytesOf(length: number, seed = 1): Uint8Array {
  const out = new Uint8Array(length);
  let x = seed * 2654435761;
  for (let i = 0; i < length; i++) {
    x = (x * 1103515245 + 12345) >>> 0;
    out[i] = x >>> 24;
  }
  return out;
}

/** Streams `bytes` in pieces of the given sizes, then the rest. Counts how many pieces it gave. */
export function stream(bytes: Uint8Array, sizes: readonly number[] = [97]) {
  const state = { pieces: 0 };
  const iterable: AsyncIterable<Uint8Array> = {
    async *[Symbol.asyncIterator]() {
      let at = 0;
      let i = 0;
      while (at < bytes.byteLength) {
        const n = Math.min(sizes[Math.min(i, sizes.length - 1)], bytes.byteLength - at);
        state.pieces++;
        yield bytes.subarray(at, at + n);
        at += n;
        i++;
      }
    },
  };
  return { iterable, state };
}

export function digestOf(text: string): Uint8Array {
  return new Uint8Array(createHash('sha256').update(text).digest());
}

export function generation(seed = 7): Uint8Array {
  return bytesOf(16, seed);
}

export function journalOf(r: JournalResult): DurableJournal {
  if (!r.ok) throw new Error(`journal refused: ${r.reason}`);
  return r.journal;
}

export async function collect(journal: DurableJournal): Promise<ReplayItem[]> {
  const out: ReplayItem[] = [];
  for await (const item of journal.replay()) out.push(item);
  return out;
}

/** The base body that a replay gives, joined. */
export function baseOf(items: readonly ReplayItem[]): Uint8Array {
  const parts = items.flatMap((i) => (i.kind === 'base' ? [i.bytes] : []));
  const out = new Uint8Array(parts.reduce((n, p) => n + p.byteLength, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.byteLength;
  }
  return out;
}

export function commandsOf(items: readonly ReplayItem[]) {
  return items.flatMap((i) =>
    i.kind === 'command'
      ? [
          {
            requestId: i.requestId,
            revision: i.revision,
            text: new TextDecoder().decode(i.payload),
          },
        ]
      : []
  );
}

export function expectNoFailure(items: readonly ReplayItem[]): void {
  expect(items.filter((i) => i.kind === 'failed')).toEqual([]);
}

/** A command record for request `id` with a text payload. */
export function command(id: number, revision: number, text = `op-${id}`, writerToken = 1) {
  return {
    requestId: id,
    contentDigest: digestOf(text),
    revision,
    writerToken,
    payload: new TextEncoder().encode(text),
  };
}

// A toy worker for the replay verifier tests. The journal never sees this model: it only streams
// opaque bytes. An uploaded body starts the state at its SHA-256. A toy checkpoint body holds a
// state after a marker, then filler. Each command folds its payload into the state. So a checkpoint
// body that does not hold the state at its revision replays to another state.

const STATE_MARK = new TextEncoder().encode('TOYSTATE');
const STATE_BYTES = STATE_MARK.byteLength + 32;
/** The largest base body the toy worker reads: every test body is far smaller. */
const TOY_BODY_LIMIT = 16 * 1024;

const sha = (...parts: Uint8Array[]): Uint8Array => {
  const h = createHash('sha256');
  for (const p of parts) h.update(p);
  return new Uint8Array(h.digest());
};

/** The toy state and revision that a replay reaches, or null for a failed replay. */
export async function toyReplay(
  items: AsyncIterable<ReplayItem>
): Promise<{ readonly state: Uint8Array; readonly revision: number } | null> {
  const body: Uint8Array[] = [];
  let bodyBytes = 0;
  let state: Uint8Array | null = null;
  let revision = 0;
  for await (const item of items) {
    if (item.kind === 'failed') return null;
    if (item.kind === 'base') {
      if (state !== null) return null;
      bodyBytes += item.bytes.byteLength;
      if (bodyBytes > TOY_BODY_LIMIT) return null;
      body.push(item.bytes);
      revision = item.revision;
      continue;
    }
    if (state === null) state = toyStart(body, bodyBytes);
    state = sha(state, item.payload);
    revision = item.revision;
  }
  if (bodyBytes === 0) return null;
  return { state: state ?? toyStart(body, bodyBytes), revision };
}

function toyStart(parts: readonly Uint8Array[], bytes: number): Uint8Array {
  const whole = new Uint8Array(bytes);
  let at = 0;
  for (const p of parts) {
    whole.set(p, at);
    at += p.byteLength;
  }
  const marked = bytes >= STATE_BYTES && STATE_MARK.every((b, i) => whole[i] === b);
  return marked ? whole.slice(STATE_MARK.byteLength, STATE_BYTES) : sha(whole);
}

/** A toy checkpoint body of `size` bytes that holds the current state of `journal`. */
export async function toyImage(journal: DurableJournal, size = STATE_BYTES): Promise<Uint8Array> {
  if (size < STATE_BYTES) throw new Error('toy image size');
  const now = await toyReplay(journal.replay());
  if (now === null) throw new Error('toy replay');
  const out = new Uint8Array(size);
  out.set(STATE_MARK, 0);
  out.set(now.state, STATE_MARK.byteLength);
  out.set(bytesOf(size - STATE_BYTES, 5), STATE_BYTES);
  return out;
}

/**
 * A trusted in-process verifier over the toy worker: true only when both replays succeed, reach
 * the candidate revision, and reach the same state. It keeps each candidate it was given.
 */
export function toyVerifier(): ReplayVerifier & { readonly seen: ReplayCandidate[] } {
  const seen: ReplayCandidate[] = [];
  const verify = async (c: ReplayCandidate): Promise<boolean> => {
    seen.push(c);
    const source = await toyReplay(c.source.replay());
    const candidate = await toyReplay(c.candidate.replay());
    if (source === null || candidate === null) return false;
    if (source.revision !== c.revision || candidate.revision !== c.revision) return false;
    return source.state.every((b, i) => candidate.state[i] === b);
  };
  return Object.assign(verify, { seen });
}
