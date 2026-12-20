/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Confirms one prepared write in its worker after the journal answered `durable` (server task
 * 2.3; design section 2, "Durable edits"). It follows `writer-open.ts`: one maintenance operation
 * on the job lane under the fixed maintenance budgets, through the one operation slot, with the
 * fixed codecs of `workbook-wire/write.ts`. The supervisor reads no workbook content here.
 *
 * The caller calls it only right after a `prepared` write and its `durable` journal commit, and
 * disposes the worker on `null` before it delivers anything. This module keeps no state: the
 * body is 24 fixed bytes, the reply at most `CONFIRM_REPLY_BYTES`, and both belong to one call.
 */
import { collectBody } from '../transport/incoming';
import {
  CONFIRM_BODY_BYTES,
  CONFIRM_REPLY_BYTES,
  type ConfirmBody,
  type ConfirmReply,
  type WireFault,
  type WireReceipt,
  confirmAnswers,
  decodeConfirmReply,
  encodeConfirmBody,
  isWireReceipt,
} from '../workbook-wire/write';
import { type MaintenanceDeps, maintenanceExhausted } from './maintenance';
import type { ReplyMetadata } from './metadata';

export type ConfirmedWrite = Extract<ConfirmReply, { kind: 'confirmed' }>;

/**
 * Sends the confirm of the held write `receipt` at the durable journal `sequence`, and returns
 * the worker's confirmed reply. `null` on any other result, so the caller fails closed:
 *
 * - an invalid receipt or sequence (no operation starts);
 * - an operation that did not complete: cancelled, killed, lost, refused or not started;
 * - a completed or refused operation past a maintenance budget by its final readings
 *   (`maintenanceExhausted`), even when its reply is a confirmation;
 * - reply metadata other than `ok`, `none`, the receipt revision and a zero replay boundary;
 * - a reply that does not decode, a refused confirm, or a confirmation of another request id,
 *   another sequence or another revision (`confirmAnswers`).
 *
 * The worker decodes attacker-controlled bytes, so none of these checks trusts its reply.
 */
export async function confirmJournalWrite(
  deps: MaintenanceDeps,
  receipt: WireReceipt,
  sequence: number
): Promise<ConfirmedWrite | null> {
  if (!isWireReceipt(receipt)) return null;
  const sent: ConfirmBody = { requestId: receipt.requestId, sequence };
  const body = encodeConfirmBody(sent);
  if (body === null) return null;
  let reply: ReplyMetadata | null = null;
  let decoded: ConfirmReply | WireFault | null = null;
  const ticket = deps.runner.enqueue({
    command: 'confirm',
    job: 0,
    attempt: 1,
    // The worker refuses a confirm whose revision is not the held one (`revision`).
    revision: receipt.revision,
    replyMaxBytes: CONFIRM_REPLY_BYTES,
    body: { maxBytes: CONFIRM_BODY_BYTES, chunks: [body] },
    cpuRemainingMicros: deps.limits.own.maintenanceCpuMicros,
    elapsedRemainingMs: deps.limits.own.maintenanceElapsedMs,
    lane: 'job',
    onReply: async (meta, replyBody) => {
      reply = meta;
      if (meta.status !== 'ok') return replyBody.discard();
      const read = await collectBody(replyBody, CONFIRM_REPLY_BYTES);
      if (read.ok) decoded = decodeConfirmReply(read.bytes);
    },
  });
  if (ticket === undefined) return null;
  const result = await ticket.done;
  deps.ended('confirm', result);
  if (maintenanceExhausted(result, deps.limits) || result.end !== 'completed') return null;
  const meta = reply as ReplyMetadata | null;
  // `onReply` decodes only an `ok` reply, so any other status leaves `decoded` null.
  if (
    meta === null ||
    meta.reason !== 'none' ||
    meta.revision !== receipt.revision ||
    meta.replayBoundary !== 0
  )
    return null;
  const out = decoded as ConfirmReply | WireFault | null;
  if (out === null || out.kind !== 'confirmed' || !confirmAnswers(out, sent, receipt)) return null;
  return out;
}
