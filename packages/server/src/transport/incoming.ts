/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The receiving end of one stream: an upload at the responder, or a reply at the initiator.
 * Each page holds consumer credit until its single-use `release`. The connection charges the
 * page bytes before it allocates them and returns the credit on release.
 */
import type { ChannelName, ExchangeReason } from './types';

/**
 * One received page. Its bytes stay readable until the consumer releases it. When the exchange
 * ends first, the transport takes back the page's credit and charge, and the bytes stay
 * readable: the consumer then owns them, and `release` returns false.
 */
export interface Page {
  /** The page bytes. Reading them after the consumer's own release throws. */
  readonly bytes: Uint8Array;
  readonly length: number;
  /** Returns the page credit. Returns true only on the first call. */
  release(): boolean;
}

/** The next step of a body. */
export type BodyRead =
  | { readonly kind: 'page'; readonly page: Page }
  | { readonly kind: 'end' }
  | { readonly kind: 'aborted'; readonly reason: ExchangeReason };

/** A received stream with its validated metadata. */
export interface IncomingBody {
  readonly channel: ChannelName;
  /** Metadata that the validator accepted. The bytes stay valid until the exchange ends. */
  readonly metadata: Uint8Array;
  /** The body bound that the sender declared. Received bytes never exceed it. */
  readonly declaredMaxBytes: number;
  /** Waits for the next page, the end or an abort. Only one call can wait at a time. */
  next(): Promise<BodyRead>;
  /** Drops queued and later pages and returns their credit. */
  discard(): void;
}

/** Called by a page on its first release. */
export type PageReleaser = (page: PageRecord) => void;

/** The connection-side record of one held page. */
export class PageRecord implements Page {
  private data: Uint8Array | null;
  private revoked = false;
  readonly length: number;

  constructor(
    data: Uint8Array,
    readonly channel: ChannelName,
    readonly exchange: number,
    readonly arrivedAtMs: number,
    private readonly releaser: PageReleaser
  ) {
    this.data = data;
    this.length = data.length;
  }

  get bytes(): Uint8Array {
    if (this.data === null) throw new RangeError('The page was released.');
    return this.data;
  }

  get released(): boolean {
    return this.data === null || this.revoked;
  }

  release(): boolean {
    if (this.released) return false;
    this.data = null;
    this.releaser(this);
    return true;
  }

  /**
   * Takes back the credit and charge of a page that the consumer may hold, without making its
   * bytes unreadable. A consumer that awaited the page before the exchange ended can still read
   * it. Returns true only on the first call.
   */
  revoke(): boolean {
    if (this.released) return false;
    this.revoked = true;
    this.releaser(this);
    return true;
  }
}

/** The receiving state of one stream. The connection drives it. */
export class IncomingStream implements IncomingBody {
  /** The next data sequence. The end frame carries the page count plus one. */
  nextSeq = 1;
  /** Bytes that checked data headers declared, delivered or dropped. The body bound uses it. */
  admittedBytes = 0;
  /** Pages and bytes that reached this stream complete. Dropped pages do not count. */
  receivedBytes = 0;
  receivedPages = 0;
  ended = false;
  discarding = false;
  abortReason: ExchangeReason | null = null;
  private readonly queue: PageRecord[] = [];
  /** Pages handed to the consumer and not released yet. */
  private readonly lent = new Set<PageRecord>();
  /** Wakes the one pending read. The read takes its result after the wake, not before. */
  private waiter: (() => void) | null = null;
  private reading = false;

  constructor(
    readonly channel: ChannelName,
    readonly metadata: Uint8Array,
    readonly declaredMaxBytes: number,
    private readonly onSettledChange: () => void
  ) {}

  /** A frozen view that exposes only the consumer methods. */
  facade(): IncomingBody {
    return Object.freeze({
      channel: this.channel,
      metadata: this.metadata,
      declaredMaxBytes: this.declaredMaxBytes,
      next: () => this.next(),
      discard: () => this.discard(),
    });
  }

  /** True when the stream ended and the consumer released every page. */
  get drained(): boolean {
    return this.ended && this.queue.length === 0 && this.lent.size === 0;
  }

  /** True when the connection drops pages instead of buffering them. */
  get dropping(): boolean {
    return this.discarding || this.abortReason !== null;
  }

  /**
   * Waits for the next result. A wake only signals. The read takes its result against the
   * stream state when it resumes, so an abort or discard that happens between the wake and the
   * read wins, and no released page is handed out.
   */
  async next(): Promise<BodyRead> {
    if (this.reading) throw new Error('Only one body read can wait at a time.');
    this.reading = true;
    try {
      for (;;) {
        const ready = this.take();
        if (ready !== null) return ready;
        await new Promise<void>((resolve) => {
          this.waiter = resolve;
        });
      }
    } finally {
      this.reading = false;
    }
  }

  discard(): void {
    if (this.discarding) return;
    this.discarding = true;
    this.dropQueued();
    this.wake();
    this.onSettledChange();
  }

  /**
   * Counts a checked data header once, before its payload, so the sequence and the declared
   * bound move exactly once for each page on the wire, whether it is delivered or dropped.
   */
  admit(length: number): void {
    this.admittedBytes += length;
    this.nextSeq += 1;
  }

  /**
   * Adds a complete page that the connection charged and allocated. Returns false, and keeps
   * nothing, when the stream drops pages: the caller then returns the charge and the credit.
   */
  push(page: PageRecord): boolean {
    if (this.dropping) return false;
    this.receivedPages += 1;
    this.receivedBytes += page.length;
    this.queue.push(page);
    this.wake();
    return true;
  }

  markEnded(): void {
    this.ended = true;
    this.wake();
    this.onSettledChange();
  }

  /** Ends the stream with a reason and force-releases every held page. */
  abort(reason: ExchangeReason): void {
    if (this.abortReason !== null) return;
    this.abortReason = reason;
    this.dropQueued();
    for (const page of [...this.lent]) page.revoke();
    this.wake();
  }

  /** Called by the connection when a page from this stream is released. */
  forget(page: PageRecord): void {
    this.lent.delete(page);
  }

  private dropQueued(): void {
    for (const page of this.queue.splice(0)) page.release();
  }

  private take(): BodyRead | null {
    if (this.abortReason !== null) return { kind: 'aborted', reason: this.abortReason };
    const page = this.queue.shift();
    if (page !== undefined) {
      this.lent.add(page);
      return { kind: 'page', page };
    }
    if (this.ended || this.discarding) return { kind: 'end' };
    return null;
  }

  private wake(): void {
    const waiter = this.waiter;
    this.waiter = null;
    waiter?.();
  }
}

/**
 * Reads a whole body into one buffer, up to `maxBytes`. For small bodies only, such as an edit
 * batch or a test. A body above `maxBytes` aborts the read and discards the rest.
 */
export async function collectBody(
  body: IncomingBody,
  maxBytes: number
): Promise<
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly reason: ExchangeReason }
> {
  const limit = Math.min(maxBytes, body.declaredMaxBytes);
  const parts: Uint8Array[] = [];
  let total = 0;
  try {
    for (;;) {
      const read = await body.next();
      if (read.kind === 'aborted') return { ok: false, reason: read.reason };
      if (read.kind === 'end') break;
      if (read.page.length > limit - total) {
        read.page.release();
        body.discard();
        return { ok: false, reason: 'body-too-large' };
      }
      parts.push(read.page.bytes.slice());
      total += read.page.length;
      read.page.release();
    }
  } catch {
    // A concurrent read, or a page that the caller released itself. Never reject.
    body.discard();
    return { ok: false, reason: 'handler-failed' };
  }
  const bytes = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    bytes.set(part, offset);
    offset += part.length;
  }
  return { ok: true, bytes };
}
