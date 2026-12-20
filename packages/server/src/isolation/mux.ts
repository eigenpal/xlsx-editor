/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Byte multiplexing of worker stdio after release, version 1 (server-workbook-calculation, design
 * section 6: "Keep the supervisor on bounded messages"). The record format is a project decision.
 *
 * Before release, the worker writes one line, `R1`, and the supervisor writes one line, the
 * release. From the release on, both directions carry records only:
 *
 * | Offset | Size | Field |
 * | --- | --- | --- |
 * | 0 | 1 | tag: 1 control, 2 data, 3 end of data |
 * | 1 | 4 | payload length, unsigned big-endian |
 *
 * A control record holds one control line without its newline (see `control.ts`). A data record
 * holds opaque bytes of the payload transport, which does its own framing and credit. An end
 * record has no payload and ends the data stream of its sender. The decoder checks each header
 * before it reads a payload byte. It never buffers a data payload: it passes each fragment on at
 * once, so its memory use is fixed. This module imports nothing, because the worker bundle
 * includes it.
 */

export const MUX_CONTROL = 1;
export const MUX_DATA = 2;
export const MUX_END = 3;
export const MUX_HEADER_BYTES = 5;
/** Largest control record payload. */
export const MAX_MUX_CONTROL = 63;
/** Largest data record payload. A larger write is split. */
export const MAX_MUX_DATA = 64 * 1024;

export type MuxViolation =
  | 'record-unknown'
  | 'record-too-large'
  | 'control-output-too-large'
  | 'control-not-ascii'
  | 'record-after-end'
  | 'refused';

/** Receives decoded records. A method returns false to refuse the record: decoding then stops. */
export interface MuxSink {
  control(line: string): boolean;
  data(fragment: Uint8Array): boolean;
  end(): boolean;
}

export function muxRecord(tag: number, payload: Uint8Array = new Uint8Array(0)): Uint8Array {
  const out = new Uint8Array(MUX_HEADER_BYTES + payload.length);
  out[0] = tag;
  new DataView(out.buffer).setUint32(1, payload.length, false);
  out.set(payload, MUX_HEADER_BYTES);
  return out;
}

export function muxControl(line: string): Uint8Array {
  if (line.length > MAX_MUX_CONTROL || !/^[\x20-\x7e]*$/.test(line))
    throw new RangeError('control line');
  const bytes = new Uint8Array(line.length);
  for (let i = 0; i < line.length; i++) bytes[i] = line.charCodeAt(i);
  return muxRecord(MUX_CONTROL, bytes);
}

/** Data records for one chunk, each at most `MAX_MUX_DATA` bytes of payload. */
export function muxData(chunk: Uint8Array): Uint8Array[] {
  const out: Uint8Array[] = [];
  for (let at = 0; at < chunk.length; at += MAX_MUX_DATA) {
    out.push(muxRecord(MUX_DATA, chunk.subarray(at, Math.min(chunk.length, at + MAX_MUX_DATA))));
  }
  return out;
}

/**
 * A second control budget for lines that start with one fixed byte. Only the test-only worker
 * meter uses it, so its lines do not consume the control budget of a long resident worker.
 */
export interface MuxSideBudget {
  readonly lead: number;
  readonly maxTotal: number;
}

export class MuxDecoder {
  readonly #sink: MuxSink;
  readonly #maxControlTotal: number;
  readonly #side: MuxSideBudget | null;
  #sideTotal = 0;
  readonly #header = new Uint8Array(MUX_HEADER_BYTES);
  #headerUsed = 0;
  #tag = 0;
  #remaining = 0;
  #inPayload = false;
  #control = '';
  #controlTotal = 0;
  #ended = false;
  #violation: MuxViolation | null = null;

  /**
   * `maxControlTotal` caps the control payload bytes over the whole stream. Without `side`, each
   * control record is charged at its header. With `side`, it is charged when complete, at most
   * `MAX_MUX_CONTROL` bytes later, to the budget that its first byte selects.
   */
  constructor(sink: MuxSink, maxControlTotal: number, side: MuxSideBudget | null = null) {
    this.#sink = sink;
    this.#maxControlTotal = maxControlTotal;
    this.#side = side;
  }

  get violation(): MuxViolation | null {
    return this.#violation;
  }

  #stop(v: MuxViolation): void {
    this.#violation = v;
  }

  push(chunk: Uint8Array): void {
    let i = 0;
    while (i < chunk.length && this.#violation === null) {
      if (!this.#inPayload) {
        const take = Math.min(MUX_HEADER_BYTES - this.#headerUsed, chunk.length - i);
        this.#header.set(chunk.subarray(i, i + take), this.#headerUsed);
        this.#headerUsed += take;
        i += take;
        if (this.#headerUsed < MUX_HEADER_BYTES) return;
        this.#headerUsed = 0;
        this.#beginRecord();
        continue;
      }
      const take = Math.min(this.#remaining, chunk.length - i);
      const part = chunk.subarray(i, i + take);
      i += take;
      this.#remaining -= take;
      if (this.#tag === MUX_DATA) {
        if (!this.#sink.data(part)) return this.#stop('refused');
      } else {
        for (const b of part) {
          if (b < 0x20 || b > 0x7e) return this.#stop('control-not-ascii');
          this.#control += String.fromCharCode(b);
        }
      }
      if (this.#remaining === 0) this.#endRecord();
    }
  }

  #beginRecord(): void {
    const tag = this.#header[0];
    const length = new DataView(this.#header.buffer).getUint32(1, false);
    // After the end of data, control records still flow: the worker reports done after it.
    if (this.#ended && tag !== MUX_CONTROL) return this.#stop('record-after-end');
    if (tag === MUX_CONTROL) {
      if (length > MAX_MUX_CONTROL) return this.#stop('record-too-large');
      if (this.#side === null) {
        if (this.#controlTotal + length > this.#maxControlTotal)
          return this.#stop('control-output-too-large');
        this.#controlTotal += length;
      }
    } else if (tag === MUX_DATA) {
      if (length === 0 || length > MAX_MUX_DATA) return this.#stop('record-too-large');
    } else if (tag === MUX_END) {
      if (length !== 0) return this.#stop('record-too-large');
    } else {
      return this.#stop('record-unknown');
    }
    this.#tag = tag;
    this.#remaining = length;
    this.#inPayload = length > 0;
    if (length === 0) this.#endRecord();
  }

  #endRecord(): void {
    this.#inPayload = false;
    if (this.#tag === MUX_CONTROL) {
      const line = this.#control;
      this.#control = '';
      if (this.#side !== null) {
        const side = line.length > 0 && line.charCodeAt(0) === this.#side.lead;
        const total = (side ? this.#sideTotal : this.#controlTotal) + line.length;
        if (total > (side ? this.#side.maxTotal : this.#maxControlTotal))
          return this.#stop('control-output-too-large');
        if (side) this.#sideTotal = total;
        else this.#controlTotal = total;
      }
      if (!this.#sink.control(line)) this.#stop('refused');
    } else if (this.#tag === MUX_END) {
      this.#ended = true;
      if (!this.#sink.end()) this.#stop('refused');
    }
  }
}
