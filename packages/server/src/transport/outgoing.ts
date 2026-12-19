/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The sending end of one stream. It pulls one chunk at a time from the caller's source, and
 * only when the channel has credit, so the transport never buffers a body. It splits a chunk
 * into pages by view, without a copy.
 */
import type { ChannelName } from './types';

/**
 * An opaque body: one byte array, or a bounded source of chunks. `maxBytes` is the declared
 * bound. A source that yields more fails the stream.
 */
export type OutgoingBody =
  | Uint8Array
  | {
      readonly maxBytes: number;
      readonly chunks: Iterable<Uint8Array> | AsyncIterable<Uint8Array>;
    };

type ChunkIterator = Iterator<Uint8Array> | AsyncIterator<Uint8Array>;

export type SourceFault = 'body-too-large' | 'handler-failed';

/** The next frame that a stream wants to send. */
export type OutgoingStep =
  | { readonly kind: 'open' }
  | { readonly kind: 'data'; readonly bytes: Uint8Array }
  | { readonly kind: 'end' }
  | { readonly kind: 'fetch' }
  | { readonly kind: 'wait' };

export class OutgoingStream {
  openSent = false;
  endQueued = false;
  stopped = false;
  fetching = false;
  sourceDone = false;
  /** The next data sequence. */
  seq = 1;
  sentBytes = 0;
  sentPages = 0;
  private pulledBytes = 0;
  private chunk: Uint8Array | null = null;
  private offset = 0;
  private iterator: ChunkIterator | null;

  private constructor(
    readonly channel: ChannelName,
    readonly metadata: Uint8Array,
    readonly maxBodyBytes: number,
    iterator: ChunkIterator | null,
    private readonly pageBytes: number
  ) {
    this.iterator = iterator;
    this.sourceDone = iterator === null;
  }

  /** Builds a stream or names the first fault of the body. */
  static create(
    channel: ChannelName,
    metadata: Uint8Array,
    body: OutgoingBody | undefined,
    pageBytes: number
  ): OutgoingStream | 'invalid-body' {
    if (body === undefined) return new OutgoingStream(channel, metadata, 0, null, pageBytes);
    if (body instanceof Uint8Array) {
      const iterator = body.length === 0 ? null : [body][Symbol.iterator]();
      return new OutgoingStream(channel, metadata, body.length, iterator, pageBytes);
    }
    if (
      typeof body !== 'object' ||
      body === null ||
      !Number.isSafeInteger(body.maxBytes) ||
      body.maxBytes < 0
    ) {
      return 'invalid-body';
    }
    try {
      const source = body.chunks as Partial<AsyncIterable<Uint8Array> & Iterable<Uint8Array>>;
      const asyncFactory = source[Symbol.asyncIterator];
      const syncFactory = source[Symbol.iterator];
      const iterator: ChunkIterator | null =
        typeof asyncFactory === 'function'
          ? asyncFactory.call(source)
          : typeof syncFactory === 'function'
            ? syncFactory.call(source)
            : null;
      if (iterator === null) return 'invalid-body';
      return new OutgoingStream(channel, metadata, body.maxBytes, iterator, pageBytes);
    } catch {
      return 'invalid-body';
    }
  }

  /** The next step, given whether the channel has credit now. */
  step(hasCredit: boolean): OutgoingStep {
    if (this.stopped || this.endQueued) return { kind: 'wait' };
    if (!this.openSent) return hasCredit ? { kind: 'open' } : { kind: 'wait' };
    if (this.chunk !== null) {
      if (!hasCredit) return { kind: 'wait' };
      const end = Math.min(this.chunk.length, this.offset + this.pageBytes);
      return { kind: 'data', bytes: this.chunk.subarray(this.offset, end) };
    }
    if (this.sourceDone) return { kind: 'end' };
    if (this.fetching || !hasCredit) return { kind: 'wait' };
    return { kind: 'fetch' };
  }

  /**
   * True while the stream holds a pulled chunk or waits for one. Each such stream claims one
   * channel credit, so a channel never pulls more chunks than it can send.
   */
  get claimsCredit(): boolean {
    return !this.stopped && (this.fetching || this.chunk !== null);
  }

  /** True when the stream cannot move without channel credit. */
  needsCredit(): boolean {
    if (this.stopped || this.endQueued) return false;
    if (!this.openSent || this.chunk !== null) return true;
    return !this.sourceDone && !this.fetching;
  }

  /** Records a sent data page. */
  sent(bytes: number): void {
    this.offset += bytes;
    this.sentBytes += bytes;
    this.sentPages += 1;
    this.seq += 1;
    if (this.chunk !== null && this.offset >= this.chunk.length) {
      this.chunk = null;
      this.offset = 0;
    }
  }

  /** Pulls one chunk. Resolves to null on success, or to a fault. */
  async fetch(): Promise<SourceFault | null> {
    const iterator = this.iterator;
    if (iterator === null || this.stopped) return null;
    this.fetching = true;
    try {
      for (;;) {
        const result = await iterator.next();
        if (this.stopped) return null;
        if (result.done === true) {
          this.sourceDone = true;
          this.iterator = null;
          return null;
        }
        const value: unknown = result.value;
        if (!(value instanceof Uint8Array)) return 'handler-failed';
        if (value.length > this.maxBodyBytes - this.pulledBytes) return 'body-too-large';
        if (value.length === 0) continue;
        this.pulledBytes += value.length;
        this.chunk = value;
        this.offset = 0;
        return null;
      }
    } catch {
      return 'handler-failed';
    } finally {
      this.fetching = false;
    }
  }

  /** Stops the stream, drops the held chunk and lets the source clean up. */
  stop(): void {
    if (this.stopped) return;
    this.stopped = true;
    this.chunk = null;
    const iterator = this.iterator;
    this.iterator = null;
    if (iterator !== null && !this.sourceDone && typeof iterator.return === 'function') {
      try {
        void Promise.resolve(iterator.return()).catch(() => undefined);
      } catch {
        // A source that throws on return has nothing left for the transport to release.
      }
    }
  }
}
