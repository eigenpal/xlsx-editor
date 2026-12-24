/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The supervisor sends the bounded command through edit admission. Preparation is
 * private. Read its reply only after the terminal admission decision (server design
 * sections 2 and 6). No journal commit is possible from a partial or late answer.
 */
import { createHash } from 'node:crypto';
import { collectBody } from '../transport/incoming';
import { decodeWriteReply, WRITE_REPLY_MAX_BYTES, type WriteReply } from '../workbook-wire/write';
import type { CommandSink, SubmitResult, SupervisorCommand } from './supervisor-types';
import type { WriteRequest, WriteResult } from './writer-types';
import { gateAllows } from './wiring';

/** A preparation never checks the journal, so it never refuses its room. */
type PrepareFailure = Exclude<
  Extract<WriteResult, { ok: false }>,
  { readonly reason: 'write-capacity' }
>;

export type Preparation =
  | { readonly ok: true; readonly reply: WriteReply }
  | (PrepareFailure & { readonly started: boolean });

export interface PreparePort {
  submit(
    command: SupervisorCommand<'write'>,
    content: string,
    observation?: { job: number | null }
  ): SubmitResult;
  cancel(session: number, request: number, reason?: 'client' | 'preempted'): void;
}

type Answer = Parameters<NonNullable<CommandSink['reply']>>[0];
type End = Parameters<CommandSink['ended']>[0];

function failure(end: End): PrepareFailure['reason'] {
  if (end.cancelReason === 'cpu-budget' || end.cancelReason === 'elapsed-budget')
    return end.cancelReason;
  if (end.cause === 'memory-limit' || end.cause === 'cpu-limit') return end.cause;
  if (end.shutdown) return 'closed';
  return end.cause === 'cancelled' ? 'aborted' : 'write-failed';
}

export async function prepareWrite(
  port: PreparePort,
  input: WriteRequest,
  revision: number,
  active: () => boolean,
  observation?: { job: number | null }
): Promise<Preparation> {
  const { tenant, workbook, session, request, signal, bytes, checkExecution } = input;
  const content = createHash('sha256').update(bytes).digest('hex');
  let done!: (end: End) => void;
  const ended = new Promise<End>((resolve) => {
    done = resolve;
  });
  let answer: Answer | undefined;
  let started = false;
  const sink: CommandSink = {
    reply(value) {
      answer = value;
    },
    ended: done,
  };
  const submit = port.submit(
    {
      kind: 'write',
      tenant,
      workbook,
      session,
      request,
      revision,
      body: bytes,
      sink,
      checkExecution: () => {
        if (!active() || !gateAllows(checkExecution) || !active()) return false;
        started = true;
        return true;
      },
    },
    content,
    observation
  );
  if (!submit.ok) {
    return {
      ok: false,
      started: false,
      reason: submit.reason,
      ...(submit.admission !== 'none' && { admission: submit.admission }),
    };
  }
  // Request IDs here identify a transport attempt. Only the worker compares
  // command IDs, including on the retry of an already committed edit.
  if (submit.outcome !== 'queued') return { ok: false, started: false, reason: 'invalid-command' };
  const cancel = () => port.cancel(session, request);
  signal.addEventListener('abort', cancel, { once: true });
  try {
    if (signal.aborted) cancel();
    const end = await ended;
    if (
      end.cause !== 'completed' ||
      !answer ||
      answer.status !== 'ok' ||
      answer.revision !== revision
    ) {
      await answer?.body.discard();
      return { ok: false, started, reason: failure(end) };
    }
    const result = await collectBody(answer.body, WRITE_REPLY_MAX_BYTES);
    const reply = result.ok ? decodeWriteReply(result.bytes) : null;
    if (!reply || reply.kind === 'fault')
      return { ok: false, started: true, reason: 'write-failed' };
    return { ok: true, reply };
  } finally {
    signal.removeEventListener('abort', cancel);
  }
}
