/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * An admitted save returns a private receipt. The worker streams bytes only into a
 * reserved slot. Granting access to that slot is a later decision (design section 5).
 */
import { createHash } from 'node:crypto';
import type { SaveLease } from '../residency/manager-types';
import { encodeSaveCommand, SAVE_HEADER_BYTES } from '../workbook-wire/save';
import type { SaveHeader } from '../workbook-wire/save-types';
import { receiveSave } from './save-stream';
import type { SaveIntent, SaveRequest, SaveResult } from './save-types';
import type { CommandSink, SubmitResult, SupervisorCommand } from './supervisor-types';
import { gateAllows } from './wiring';

export interface SavePort {
  /** Whether a published result of `revision` was seen, in any worker of the session. */
  hasResult(session: number, revision: number): boolean;
  submitSave(command: SupervisorCommand<'save'>, intent: SaveIntent): SubmitResult;
  cancel(session: number, request: number, reason?: 'client' | 'preempted'): void;
}

type End = Parameters<CommandSink['ended']>[0];
type Refusal = Extract<SaveResult, { ok: false }>;

function failure(end: End): Refusal['reason'] {
  if (end.cancelReason === 'cpu-budget' || end.cancelReason === 'elapsed-budget')
    return end.cancelReason;
  if (end.cause === 'memory-limit' || end.cause === 'cpu-limit') return end.cause;
  if (end.shutdown) return 'closed';
  return end.cause === 'cancelled' ? 'aborted' : 'save-failed';
}

export async function saveOperation(
  port: SavePort,
  input: SaveRequest,
  lease: SaveLease,
  writerToken: number,
  sheets: number,
  ioChunkBytes: number,
  active: () => boolean
): Promise<{ ok: true; header: SaveHeader } | Refusal> {
  const {
    tenant,
    workbook,
    session,
    request,
    signal,
    revision,
    generation,
    kind,
    unattended,
    maxOutputBytes,
  } = input;
  const bytes = encodeSaveCommand({
    revision,
    generation,
    kind,
    unattended,
    maxOutputBytes,
    writerToken,
    calculated: port.hasResult(session, revision),
  });
  if (!bytes) return { ok: false, reason: 'invalid-command' };
  const content = createHash('sha256').update(bytes).digest('hex');
  let done!: (end: End) => void;
  const ended = new Promise<End>((resolve) => {
    done = resolve;
  });
  let header: SaveHeader | null = null;
  let denied = false;
  const submit = port.submitSave(
    {
      kind: 'save',
      tenant,
      workbook,
      session,
      request,
      revision,
      body: bytes,
      sink: { ended: done },
      checkExecution: () => {
        if (!active()) return false;
        denied = !gateAllows(input.checkExecution);
        return !denied && active();
      },
    },
    {
      content,
      replyMaxBytes: SAVE_HEADER_BYTES + maxOutputBytes,
      stream: async (meta, body) => {
        if (meta.status !== 'ok' || meta.revision !== revision || !active()) {
          await body.discard();
          return;
        }
        header = await receiveSave(
          body,
          lease.access,
          revision,
          maxOutputBytes,
          sheets,
          ioChunkBytes,
          active
        );
      },
    }
  );
  if (!submit.ok)
    return {
      ok: false,
      reason: submit.reason,
      ...(submit.admission !== 'none' && { admission: submit.admission }),
    };
  if (submit.outcome !== 'queued') return { ok: false, reason: 'invalid-command' };
  const cancel = () => port.cancel(session, request);
  signal.addEventListener('abort', cancel, { once: true });
  try {
    if (signal.aborted) cancel();
    const end = await ended;
    // The transport can deliver the final byte before the worker exceeds a budget.
    // Wait for both the durable write and the independent terminal decision.
    if (denied) return { ok: false, reason: 'execution-denied' };
    if (end.cause !== 'completed' || !header) return { ok: false, reason: failure(end) };
    return { ok: true, header };
  } finally {
    signal.removeEventListener('abort', cancel);
  }
}
