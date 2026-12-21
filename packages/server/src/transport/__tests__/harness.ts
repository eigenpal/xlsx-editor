/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Trusted synthetic fixtures for the transport tests. Every payload is generated here.
import { InFlightBudget } from '../budget';
import { createManualClock, type ManualClock } from '../clock';
import { createTransportConnection } from '../connection';
import type { TransportConnection } from '../connection-parts';
import type { IncomingRequest } from '../exchange';
import {
  FrameDecoder,
  type FrameHeader,
  type FrameKindName,
  encodeHeader,
  helloPayload,
} from '../frame';
import type { IncomingBody } from '../incoming';
import {
  limitsFingerprint,
  resolveTransportLimits,
  type TransportLimits,
  type TransportLimitsInput,
} from '../limits';
import type { ByteLink } from '../link';
import { createMemoryLinkPair, type MemoryLinkPair } from '../memory-link';
import type { ExchangeOutcome, MetadataValidator } from '../types';

/** Small limits so that a few bytes cover several pages. */
export const SMALL: TransportLimitsInput = {
  maxPageBytes: 16,
  maxMetadataBytes: 32,
  maxOpenExchanges: 2,
  blockedReceiverMs: 1_000,
  cancelAckMs: 250,
  channels: {
    job: { pageBytes: 16, windowPages: 2, maxBodyBytes: 4_096 },
    edit: { pageBytes: 16, windowPages: 1, maxBodyBytes: 512 },
    diagnostic: { pageBytes: 8, windowPages: 1, maxBodyBytes: 256 },
  },
};

export function limitsOf(input: TransportLimitsInput = SMALL): TransportLimits {
  const resolved = resolveTransportLimits(input);
  if (!resolved.ok) throw new Error(resolved.reason);
  return resolved.value;
}

/** Deterministic synthetic bytes. */
export function bytes(length: number, seed = 1): Uint8Array {
  const out = new Uint8Array(length);
  for (let index = 0; index < length; index += 1) out[index] = (index * 31 + seed) & 0xff;
  return out;
}

export function text(value: string): Uint8Array {
  return new TextEncoder().encode(value);
}

export interface Rig {
  readonly clock: ManualClock;
  readonly budget: InFlightBudget;
  readonly pair: MemoryLinkPair;
  readonly limits: TransportLimits;
  readonly initiator: TransportConnection;
  readonly responder: TransportConnection;
  readonly requests: IncomingRequest[];
  readonly outcomes: ExchangeOutcome[];
  /** Frames that reached the responder, in order. */
  readonly toResponder: FrameHeader[];
}

export interface RigOptions {
  readonly limits?: TransportLimitsInput;
  /** Local timeouts for one side only, merged over `limits`. They are not in the fingerprint. */
  readonly initiatorTimeouts?: Pick<TransportLimitsInput, 'blockedReceiverMs' | 'cancelAckMs'>;
  readonly responderTimeouts?: Pick<TransportLimitsInput, 'blockedReceiverMs' | 'cancelAckMs'>;
  readonly chunkBytes?: number;
  readonly pipeBytes?: number;
  readonly budgetBytes?: number;
  readonly validate?: MetadataValidator;
  readonly onRequest?: (request: IncomingRequest) => void;
}

/** Records the frame headers that cross a link toward its owner. */
export function tap(link: ByteLink, record: FrameHeader[]): ByteLink {
  const decoder = new FrameDecoder({
    header: (header) => {
      record.push(header);
      return 'skip';
    },
    frame: () => true,
    fault: () => undefined,
  });
  return {
    start: (handlers) =>
      link.start({
        ...handlers,
        data: (chunk) => {
          decoder.push(chunk);
          handlers.data(chunk);
        },
      }),
    write: (chunks, written) => link.write(chunks, written),
    end: () => link.end(),
    destroy: () => link.destroy(),
  };
}

export function rig(options: RigOptions = {}): Rig {
  const base = options.limits ?? SMALL;
  const limits = limitsOf({ ...base, ...options.initiatorTimeouts });
  const responderLimits = limitsOf({ ...base, ...options.responderTimeouts });
  const clock = createManualClock();
  const budget = new InFlightBudget(options.budgetBytes);
  const pair = createMemoryLinkPair({
    chunkBytes: options.chunkBytes,
    pipeBytes: options.pipeBytes,
  });
  const requests: IncomingRequest[] = [];
  const outcomes: ExchangeOutcome[] = [];
  const toResponder: FrameHeader[] = [];
  const validate = options.validate ?? (() => true);
  const initiator = createTransportConnection({
    role: 'initiator',
    link: pair.a,
    limits,
    budget,
    clock,
    validateMetadata: validate,
    onOutcome: (outcome) => outcomes.push(outcome),
  });
  const responder = createTransportConnection({
    role: 'responder',
    link: tap(pair.b, toResponder),
    limits: responderLimits,
    budget,
    clock,
    validateMetadata: validate,
    onRequest: options.onRequest ?? ((request) => requests.push(request)),
    onOutcome: (outcome) => outcomes.push(outcome),
  });
  if (!initiator.ok || !responder.ok) throw new Error('rig refused');
  return {
    clock,
    budget,
    pair,
    limits,
    initiator: initiator.value,
    responder: responder.value,
    requests,
    outcomes,
    toResponder,
  };
}

/** Reads a body page by page and releases each page. */
export async function drain(
  body: IncomingBody,
  pair: MemoryLinkPair
): Promise<{ readonly bytes: Uint8Array; readonly pages: number }> {
  const parts: number[] = [];
  let pages = 0;
  for (;;) {
    const pending = body.next();
    await pair.settle();
    const read = await pending;
    if (read.kind === 'aborted') throw new Error(`aborted: ${read.reason}`);
    if (read.kind === 'end') break;
    pages += 1;
    parts.push(...read.page.bytes);
    read.page.release();
  }
  return { bytes: Uint8Array.from(parts), pages };
}

/** A raw peer that speaks the framing directly, for fault controls. */
export interface RawPeer {
  readonly received: FrameHeader[];
  send(
    header: Omit<FrameHeader, 'length'> & { readonly length?: number },
    payload?: Uint8Array
  ): void;
  sendRaw(bytes: Uint8Array): void;
  hello(role?: 'initiator' | 'responder', fingerprint?: number): void;
}

export function rawPeer(link: ByteLink, limits: TransportLimits): RawPeer {
  const received: FrameHeader[] = [];
  const decoder = new FrameDecoder({
    header: (header) => {
      received.push(header);
      return 'skip';
    },
    frame: () => true,
    fault: () => undefined,
  });
  link.start({
    data: (chunk) => decoder.push(chunk),
    drain: () => undefined,
    end: () => undefined,
    error: () => undefined,
  });
  const send: RawPeer['send'] = (header, payload = new Uint8Array(0)) => {
    const full = { ...header, length: header.length ?? payload.length } as FrameHeader;
    link.write(
      payload.length > 0 ? [encodeHeader(full), payload] : [encodeHeader(full)],
      () => undefined
    );
  };
  return {
    received,
    send,
    sendRaw: (raw) => link.write([raw], () => undefined),
    hello: (role = 'initiator', fingerprint = limitsFingerprint(limits)) =>
      send({ kind: 'hello', channel: 0, exchange: 0, seq: 0 }, helloPayload(role, fingerprint)),
  };
}

export function kinds(headers: readonly FrameHeader[]): FrameKindName[] {
  return headers.map((header) => header.kind);
}
