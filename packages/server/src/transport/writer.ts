/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The frame writer of one connection (design section 6, "Transport"). It charges each frame
 * inside the connection's reservation before the link holds it, and discharges it when the
 * link confirms the write. At most one data frame and `controlCap` control frames are unwritten
 * at a time. Control frames do not wait for a data frame or for drain.
 */
import type { BudgetReservation } from './budget';
import type { Mutable } from './connection-parts';
import { type FrameKindName, encodeHeader } from './frame';
import type { ByteLink } from './link';
import type { ConnectionCounters } from './types';

export interface FrameWriterEvents {
  /** The link confirmed one frame. */
  written(): void;
  /** A bound failed. The owner closes the connection. */
  overflow(): void;
}

export class FrameWriter {
  /** False after a write that asked the caller to wait for drain. */
  ready = true;
  private dataInFlight = false;
  private controlInFlight = 0;
  private stopped = false;

  constructor(
    private readonly link: ByteLink,
    private readonly reservation: BudgetReservation,
    private readonly counts: Mutable<ConnectionCounters>,
    private readonly controlCap: number,
    private readonly events: FrameWriterEvents
  ) {}

  /** True when a data frame can go now. */
  get canSendData(): boolean {
    return this.ready && !this.dataInFlight;
  }

  /** True while the link holds bytes or asked for drain. */
  get stalled(): boolean {
    return this.counts.unflushedBytes > 0 || !this.ready;
  }

  data(
    kind: FrameKindName,
    channel: number,
    exchange: number,
    seq: number,
    payload: Uint8Array
  ): void {
    this.dataInFlight = true;
    this.write(kind, channel, exchange, seq, payload, true);
  }

  /**
   * Writes a control frame. `final` is for the close frame only: the cap keeps a slot for it,
   * so it skips the cap check.
   */
  control(
    kind: FrameKindName,
    channel: number,
    exchange: number,
    payload: Uint8Array,
    final = false
  ): void {
    if (!final && this.controlInFlight >= this.controlCap) {
      this.events.overflow();
      return;
    }
    this.controlInFlight += 1;
    this.counts.controlFramesSent += 1;
    this.write(kind, channel, exchange, 0, payload, false);
  }

  /** Ignores later write confirmations. The owner releases the reservation. */
  stop(): void {
    this.stopped = true;
  }

  private write(
    kind: FrameKindName,
    channel: number,
    exchange: number,
    seq: number,
    payload: Uint8Array,
    data: boolean
  ): void {
    const header = encodeHeader({ kind, channel, exchange, seq, length: payload.length });
    const bytes = header.length + payload.length;
    if (!this.reservation.charge(bytes)) {
      this.events.overflow();
      return;
    }
    this.counts.framesSent += 1;
    this.counts.unflushedBytes += bytes;
    this.counts.peakUnflushedBytes = Math.max(
      this.counts.peakUnflushedBytes,
      this.counts.unflushedBytes
    );
    const chunks = payload.length > 0 ? [header, payload] : [header];
    if (!this.link.write(chunks, () => this.onWritten(bytes, data))) this.ready = false;
  }

  private onWritten(bytes: number, data: boolean): void {
    if (this.stopped) return;
    this.reservation.discharge(bytes);
    this.counts.unflushedBytes -= bytes;
    if (data) this.dataInFlight = false;
    else this.controlInFlight -= 1;
    this.events.written();
  }
}
