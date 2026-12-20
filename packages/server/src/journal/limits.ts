/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Journal limits. They derive from the residency I/O chunk, so that every frame is one append and
// every read is one bounded read. Trusted configuration can only lower them.
import {
  COMMAND_PREFIX_BYTES,
  END_FIXED_BYTES,
  HEADER_BYTES,
  MAX_RECEIPTS,
  PROMOTE_PAYLOAD_BYTES,
  RECEIPT_BYTES,
} from './frame.ts';
import { isPositiveId, type JournalLimits } from './types.ts';

/** Room for two control frames (a fence and a promotion). */
const DEFAULT_RESERVE = 2 * (HEADER_BYTES + PROMOTE_PAYLOAD_BYTES);

/**
 * The limits for one I/O chunk size. `lower` may lower the payload and receipt bounds and may raise
 * the reserve. Returns `null` when the chunk cannot hold a full receipt snapshot or a value is out
 * of range.
 */
export function journalLimits(
  chunkBytes: number,
  lower: Partial<JournalLimits> = {}
): JournalLimits | null {
  if (!isPositiveId(chunkBytes)) return null;
  const receiptCap = Math.min(
    MAX_RECEIPTS,
    Math.floor((chunkBytes - HEADER_BYTES - END_FIXED_BYTES) / RECEIPT_BYTES)
  );
  const payloadCap = chunkBytes - HEADER_BYTES - COMMAND_PREFIX_BYTES;
  const limits: JournalLimits = {
    chunkBytes,
    maxPayloadBytes: lower.maxPayloadBytes ?? payloadCap,
    receiptLimit: lower.receiptLimit ?? receiptCap,
    reserveBytes: lower.reserveBytes ?? DEFAULT_RESERVE,
  };
  if (lower.chunkBytes !== undefined && lower.chunkBytes !== chunkBytes) return null;
  return checkLimits(limits) ? limits : null;
}

/** True when the limits are internally consistent. */
export function checkLimits(l: JournalLimits): boolean {
  if (!isPositiveId(l.chunkBytes) || !isPositiveId(l.maxPayloadBytes)) return false;
  if (!isPositiveId(l.receiptLimit) || l.receiptLimit > MAX_RECEIPTS) return false;
  if (!Number.isSafeInteger(l.reserveBytes) || l.reserveBytes < DEFAULT_RESERVE) return false;
  if (HEADER_BYTES + COMMAND_PREFIX_BYTES + l.maxPayloadBytes > l.chunkBytes) return false;
  return HEADER_BYTES + END_FIXED_BYTES + RECEIPT_BYTES * l.receiptLimit <= l.chunkBytes;
}
