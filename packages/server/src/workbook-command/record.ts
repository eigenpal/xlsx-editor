/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Persisted records and receipt snapshots: their encoding, and their exact decoding for replay.
 *
 * A record is one accepted or no-op command with its receipt, in one journal frame. The journal
 * checks the frame, but the decoder still reads the bytes as untrusted: it validates the receipt and
 * the command with the boundary rules, encodes both again and requires the same bytes, and then
 * computes the digest again. So a damaged or non-canonical record stops the replay with a typed
 * fault. It never changes what the session replays.
 */
import { exactObject, parseJsonBytes, positive, readPersistedCommand } from './decode';
import { contentDigest, isContentDigest } from './digest';
import {
  encodeCommand,
  encodeRecordBytes,
  encodeSnapshot,
  RECORD_VERSION,
  SNAPSHOT_VERSION,
} from './encode';
import { DEFAULT_COMMAND_LIMITS, type CommandLimits } from './limits';
import type {
  CommandEnvelope,
  CommandRecord,
  CommandRefusal,
  DigestPort,
  EditReceipt,
  LogicalRevision,
  ReceiptSnapshot,
  ReplayFault,
  ReplayFaultCode,
  RequestId,
} from './types';

function fault(code: ReplayFaultCode): ReplayFault {
  return Object.freeze({ ok: false, fault: code });
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  for (let i = 0; i < a.byteLength; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

/**
 * Whether the receipt revisions match its outcome: one more for an accepted command, the same for
 * a no-op.
 */
export function receiptConsistent(r: EditReceipt): boolean {
  return r.outcome === 'accepted'
    ? r.revision === r.baseRevision + 1
    : r.revision === r.baseRevision;
}

/** Reads one receipt object. `undefined` when it is not a valid, consistent receipt. */
function readReceipt(value: unknown): EditReceipt | undefined {
  const bag = exactObject(value, [
    'requestId',
    'kind',
    'baseRevision',
    'revision',
    'outcome',
    'contentDigest',
  ]);
  if (bag === undefined) return undefined;
  const { requestId, kind, baseRevision, revision, outcome, contentDigest: digest } = bag;
  if (!positive(requestId) || !positive(baseRevision) || !positive(revision)) return undefined;
  if (kind !== 'edit' && kind !== 'undo' && kind !== 'redo') return undefined;
  if (outcome !== 'accepted' && outcome !== 'no-op') return undefined;
  if (!isContentDigest(digest)) return undefined;
  const receipt: EditReceipt = Object.freeze({
    requestId: requestId as RequestId,
    kind,
    baseRevision: baseRevision as LogicalRevision,
    revision: revision as LogicalRevision,
    outcome,
    contentDigest: digest,
  });
  return receiptConsistent(receipt) ? receipt : undefined;
}

/**
 * The record bytes of a receipt and the envelope that it answers. Refuses `too-large` past
 * `maxRecordBytes`. The decoder already refused a command whose record cannot fit.
 */
export function encodeRecord(
  receipt: EditReceipt,
  envelope: CommandEnvelope,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): { readonly ok: true; readonly bytes: Uint8Array } | CommandRefusal {
  if (
    receipt.requestId !== envelope.requestId ||
    receipt.kind !== envelope.command.kind ||
    receipt.baseRevision !== envelope.command.baseRevision ||
    !receiptConsistent(receipt)
  )
    throw new RangeError('the receipt does not answer this command');
  const bytes = encodeRecordBytes(receipt, envelope.canonical);
  if (bytes.byteLength > limits.maxRecordBytes)
    return Object.freeze({ ok: false, code: 'too-large', field: 'body' });
  return { ok: true, bytes };
}

/**
 * Decodes one persisted record exactly. The bytes must be the canonical encoding of what they hold,
 * and the digest in the receipt must be the digest of the command.
 */
export async function decodeRecord(
  bytes: Uint8Array,
  port?: DigestPort,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): Promise<{ readonly ok: true; readonly record: CommandRecord } | ReplayFault> {
  if (!(bytes instanceof Uint8Array)) return fault('malformed');
  if (bytes.byteLength > limits.maxRecordBytes) return fault('too-large');
  const value = parseJsonBytes(bytes);
  const bag = exactObject(value, ['record', 'receipt', 'command']);
  if (bag === undefined || bag.record !== RECORD_VERSION) return fault('malformed');
  const receipt = readReceipt(bag.receipt);
  const command = readPersistedCommand(bag.command, limits);
  if (receipt === undefined || command === undefined) return fault('malformed');
  if (receipt.kind !== command.kind || receipt.baseRevision !== command.baseRevision)
    return fault('inconsistent');
  const canonical = encodeCommand(command);
  if (!sameBytes(encodeRecordBytes(receipt, canonical), bytes)) return fault('non-canonical');
  const digest = await contentDigest(canonical, port);
  if (!digest.ok) return fault('digest-failed');
  if (digest.digest !== receipt.contentDigest) return fault('digest-mismatch');
  return { ok: true, record: Object.freeze({ receipt, command, canonical }) };
}

/** The snapshot bytes of a receipt window. */
export { encodeSnapshot };

/**
 * Whether a session can reach this window. A session opens at revision 1, and each request adds
 * at most one revision (`receiptConsistent`), so before request `r` the revision is at most `r`.
 * The receipts chain and each adds at most one, so the first one decides: its base revision is at
 * most its request id. With no receipt held, `revision - 1` is at most `lastRequestId`. A window
 * whose older receipts expired stays valid.
 */
export function reachable(
  revision: number,
  lastRequestId: number,
  receipts: readonly EditReceipt[]
): boolean {
  const first = receipts[0];
  return first === undefined
    ? revision - 1 <= lastRequestId
    : first.baseRevision <= first.requestId;
}

/**
 * Decodes a receipt snapshot exactly. The receipts must be contiguous, end at `lastRequestId`, chain
 * their revisions, and end at the snapshot revision. A snapshot with no receipt after open has
 * revision 1.
 */
export function decodeSnapshot(
  bytes: Uint8Array,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): { readonly ok: true; readonly snapshot: ReceiptSnapshot } | ReplayFault {
  if (!(bytes instanceof Uint8Array)) return fault('malformed');
  // The largest valid snapshot: a full window of the largest receipts.
  if (bytes.byteLength > 128 + limits.receiptWindow * 256) return fault('too-large');
  const bag = exactObject(parseJsonBytes(bytes), [
    'snapshot',
    'revision',
    'lastRequestId',
    'receipts',
  ]);
  if (bag === undefined || bag.snapshot !== SNAPSHOT_VERSION) return fault('malformed');
  const { revision, lastRequestId: last, receipts: list } = bag;
  if (!positive(revision)) return fault('malformed');
  if (last !== 0 && !positive(last)) return fault('malformed');
  const lastRequestId = last as number;
  if (!Array.isArray(list)) return fault('malformed');
  if (list.length > limits.receiptWindow) return fault('too-large');
  if (lastRequestId === 0 && revision !== 1) return fault('sequence');
  const receipts: EditReceipt[] = [];
  const first = lastRequestId - list.length + 1;
  for (let i = 0; i < list.length; i += 1) {
    const receipt = readReceipt(list[i]);
    if (receipt === undefined) return fault('malformed');
    if (receipt.requestId !== first + i) return fault('sequence');
    if (i > 0 && receipt.baseRevision !== receipts[i - 1]!.revision) return fault('sequence');
    receipts.push(receipt);
  }
  if (receipts.length > 0 && receipts[receipts.length - 1]!.revision !== revision)
    return fault('sequence');
  if (!reachable(revision as number, lastRequestId, receipts)) return fault('sequence');
  const snapshot: ReceiptSnapshot = Object.freeze({
    revision: revision as LogicalRevision,
    lastRequestId,
    receipts: Object.freeze(receipts),
  });
  if (!sameBytes(encodeSnapshot(snapshot), bytes)) return fault('non-canonical');
  return { ok: true, snapshot };
}
