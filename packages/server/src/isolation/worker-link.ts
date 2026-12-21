/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The supervisor side of the payload link of one released worker (server-workbook-calculation,
 * design section 6, "Transport"). The transport connection takes it as its byte link. It writes
 * data records to the worker input and passes data fragments from the worker on at once, without
 * buffering. The transport does the framing and the credit. The worker run keeps the control
 * records, the watchdog and the exit attribution, so the transport cannot change any of them.
 */
import type { ByteLink, ByteLinkHandlers } from './byte-link';
import { MUX_END, muxControl, muxData, muxRecord } from './mux';

/** How the link reaches the worker input. */
export interface LinkOutput {
  /** Write bytes. Returns false when the caller should wait for drain. */
  write(bytes: Uint8Array, done?: () => void): boolean;
  readonly closed: boolean;
}

export class SupervisorLink implements ByteLink {
  readonly #out: LinkOutput;
  #handlers: ByteLinkHandlers | null = null;
  #live = true;
  #endSent = false;
  #peerEnded = false;

  constructor(out: LinkOutput) {
    this.#out = out;
  }

  /** `true` after `start`: the worker may send data from then on. */
  get started(): boolean {
    return this.#handlers !== null;
  }

  start(handlers: ByteLinkHandlers): void {
    if (this.#handlers !== null) throw new Error('A byte link starts once.');
    this.#handlers = handlers;
    // Open the worker side only now, so no worker byte can arrive before a handler exists.
    if (this.#out.closed) this.lost();
    else if (this.#live) this.#out.write(muxControl('L'));
  }

  write(chunks: readonly Uint8Array[], written: () => void): boolean {
    if (!this.#live || this.#endSent || this.#handlers === null || this.#out.closed) return false;
    const records = chunks.flatMap((c) => muxData(c));
    if (records.length === 0) {
      written();
      return true;
    }
    let ready = true;
    records.forEach((r, i) => {
      ready = this.#out.write(r, i === records.length - 1 ? written : undefined) && ready;
    });
    return ready;
  }

  end(): void {
    if (!this.#live) return;
    this.#live = false;
    this.#sendEnd();
  }

  destroy(): void {
    this.#live = false;
    this.#sendEnd();
  }

  #sendEnd(): void {
    if (this.#endSent || this.#handlers === null || this.#out.closed) return;
    this.#endSent = true;
    this.#out.write(muxRecord(MUX_END));
  }

  /** A data fragment from the worker. Returns false when the link cannot take it. */
  deliver(fragment: Uint8Array): boolean {
    if (this.#handlers === null || this.#peerEnded) return false;
    if (this.#live) this.#handlers.data(fragment);
    return true;
  }

  /** The worker ended its data stream. Returns false on a second end or before start. */
  peerEnd(): boolean {
    if (this.#handlers === null || this.#peerEnded) return false;
    this.#peerEnded = true;
    if (this.#live) this.#handlers.end();
    return true;
  }

  drained(): void {
    if (this.#live && !this.#endSent) this.#handlers?.drain();
  }

  /** The worker is gone or stopped. The transport sees an error unless the worker ended first. */
  lost(): void {
    if (!this.#live) return;
    this.#live = false;
    if (!this.#peerEnded) this.#handlers?.error();
  }
}
