/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The command metadata schema between the supervisor and the worker capsule (design section 6,
 * "Keep the supervisor on bounded messages"). Both sides use one fixed binary layout with exact
 * lengths, so a validator never parses text and never allocates from a declared size. The
 * transport carries these bytes as opaque exchange metadata. Payload bodies stay opaque.
 *
 * Request, 28 bytes, big-endian:
 *
 * | Offset | Size | Field |
 * | --- | --- | --- |
 * | 0 | 1 | schema version, 1 |
 * | 1 | 1 | command, 1-based index in `COMMAND_KINDS` |
 * | 2 | 2 | reserved, 0 |
 * | 4 | 8 | operation ordinal (u53 as two u32), positive |
 * | 12 | 4 | attempt, positive |
 * | 16 | 8 | revision (u53), 0 for none |
 * | 24 | 4 | reply body bound in bytes |
 *
 * Reply, 20 bytes: version, status index, reason index, reserved, revision (u53) and replay
 * boundary (u53). This module imports nothing, because the worker bundle includes it.
 */
import {
  COMMAND_KINDS,
  type CommandKind,
  REPLY_REASONS,
  REPLY_STATUSES,
  type ReplyReason,
  type ReplyStatus,
  isCount,
  isPositiveId,
} from './codes';

export const METADATA_VERSION = 1;
export const REQUEST_METADATA_BYTES = 28;
export const REPLY_METADATA_BYTES = 20;
const U32_MAX = 0xffff_ffff;
const HI_MAX = 0x1f_ffff;
const TWO_32 = 0x1_0000_0000;

/** The channel that carries each command. Echo rides the edit lane, so it keeps edit order. */
export const COMMAND_CHANNEL: Readonly<Record<CommandKind, 'job' | 'edit'>> = Object.freeze({
  echo: 'edit',
  compute: 'job',
  checkpoint: 'job',
  restore: 'job',
  open: 'job',
  view: 'edit',
  write: 'edit',
  confirm: 'job',
  save: 'job',
  calculate: 'job',
});

export interface CommandMetadata {
  readonly command: CommandKind;
  /** The executor operation ordinal: run-local and opaque. It authorizes nothing. */
  readonly op: number;
  readonly attempt: number;
  readonly revision: number;
  /** The largest reply body that the supervisor accepts. */
  readonly replyMaxBytes: number;
}

export interface ReplyMetadata {
  readonly status: ReplyStatus;
  readonly reason: ReplyReason;
  readonly revision: number;
  readonly replayBoundary: number;
}

function putU53(view: DataView, offset: number, value: number): void {
  view.setUint32(offset, Math.floor(value / TWO_32));
  view.setUint32(offset + 4, value % TWO_32);
}

function getU53(view: DataView, offset: number): number | undefined {
  const hi = view.getUint32(offset);
  if (hi > HI_MAX) return undefined;
  return hi * TWO_32 + view.getUint32(offset + 4);
}

export function encodeRequest(meta: CommandMetadata): Uint8Array | undefined {
  const command = COMMAND_KINDS.indexOf(meta.command);
  if (
    command < 0 ||
    !isPositiveId(meta.op) ||
    !isPositiveId(meta.attempt) ||
    meta.attempt > U32_MAX ||
    !isCount(meta.revision) ||
    !isCount(meta.replyMaxBytes) ||
    meta.replyMaxBytes > U32_MAX
  ) {
    return undefined;
  }
  const out = new Uint8Array(REQUEST_METADATA_BYTES);
  const view = new DataView(out.buffer);
  view.setUint8(0, METADATA_VERSION);
  view.setUint8(1, command + 1);
  putU53(view, 4, meta.op);
  view.setUint32(12, meta.attempt);
  putU53(view, 16, meta.revision);
  view.setUint32(24, meta.replyMaxBytes);
  return out;
}

export function decodeRequest(bytes: Uint8Array): CommandMetadata | undefined {
  if (!(bytes instanceof Uint8Array) || bytes.length !== REQUEST_METADATA_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint8(0) !== METADATA_VERSION || view.getUint16(2) !== 0) return undefined;
  const command = COMMAND_KINDS[view.getUint8(1) - 1];
  const op = getU53(view, 4);
  const attempt = view.getUint32(12);
  const revision = getU53(view, 16);
  if (command === undefined || !isPositiveId(op) || attempt === 0 || revision === undefined) {
    return undefined;
  }
  return Object.freeze({ command, op, attempt, revision, replyMaxBytes: view.getUint32(24) });
}

export function encodeReply(meta: ReplyMetadata): Uint8Array | undefined {
  const status = REPLY_STATUSES.indexOf(meta.status);
  const reason = REPLY_REASONS.indexOf(meta.reason);
  if (status < 0 || reason < 0 || !isCount(meta.revision) || !isCount(meta.replayBoundary)) {
    return undefined;
  }
  if (meta.replayBoundary > meta.revision) return undefined;
  const out = new Uint8Array(REPLY_METADATA_BYTES);
  const view = new DataView(out.buffer);
  view.setUint8(0, METADATA_VERSION);
  view.setUint8(1, status);
  view.setUint8(2, reason);
  putU53(view, 4, meta.revision);
  putU53(view, 12, meta.replayBoundary);
  return out;
}

export function decodeReply(bytes: Uint8Array): ReplyMetadata | undefined {
  if (!(bytes instanceof Uint8Array) || bytes.length !== REPLY_METADATA_BYTES) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint8(0) !== METADATA_VERSION || view.getUint8(3) !== 0) return undefined;
  const status = REPLY_STATUSES[view.getUint8(1)];
  const reason = REPLY_REASONS[view.getUint8(2)];
  const revision = getU53(view, 4);
  const replayBoundary = getU53(view, 12);
  if (
    status === undefined ||
    reason === undefined ||
    revision === undefined ||
    replayBoundary === undefined ||
    replayBoundary > revision
  ) {
    return undefined;
  }
  // An ok reply names no reason. A refusal or failure names one.
  if ((status === 'ok') !== (reason === 'none')) return undefined;
  return Object.freeze({ status, reason, revision, replayBoundary });
}

/**
 * The strict transport validator. A request must name a command of its channel. The diagnostic
 * channel carries no command yet, so it refuses every request.
 */
export function validateCommandMetadata(input: {
  readonly channel: 'job' | 'edit' | 'diagnostic';
  readonly direction: 'request' | 'reply';
  readonly bytes: Uint8Array;
}): boolean {
  if (input.channel === 'diagnostic') return false;
  if (input.direction === 'reply') return decodeReply(input.bytes) !== undefined;
  const meta = decodeRequest(input.bytes);
  return meta !== undefined && COMMAND_CHANNEL[meta.command] === input.channel;
}
