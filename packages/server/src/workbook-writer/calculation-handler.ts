/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The only entry to the evaluator on a writer worker. Never call it from
// open, replay, view, confirm or save. A decoded request names both the
// workbook session and the worker lease that can publish its results.
import { createHash } from 'node:crypto';
import { setImmediate } from 'node:timers/promises';
import { collectBody } from '../transport/incoming';
import type { HandlerReply, WorkbookHandlerContext } from '../supervisor/capsule';
import { GraphBudget } from '../workbook-calculation/budget';
import { WriterCalculation } from '../workbook-calculation/writer';
import type { ResultLedger } from '../workbook-results/ledger';
import {
  CALCULATION_COMMAND_MAX_BYTES,
  decodeCalculationCommand,
} from '../workbook-wire/calculate';
import {
  CALCULATION_REPLY_BYTES,
  encodeCalculationReply,
  type CalculationFailureCode,
  type CalculationReply,
} from '../workbook-wire/calculation-reply';
import type { WorkbookWriter } from './writer';

export interface CalculationTarget {
  readonly writer: WorkbookWriter;
  readonly generation: string;
  readonly token: number | undefined;
  readonly sequence: number;
  readonly ready: boolean;
  acquire(
    token: number
  ): { ledger: ResultLedger; state: { calculation?: WriterCalculation } } | null;
}

export async function serveCalculation(
  context: WorkbookHandlerContext,
  current: () => CalculationTarget | null
): Promise<HandlerReply> {
  const invalid = { ok: false, reason: 'invalid' } as const;
  const large = { ok: false, reason: 'too-large' } as const;
  if (context.limitBytes < CALCULATION_REPLY_BYTES) return large;
  const input = await collectBody(context.body, CALCULATION_COMMAND_MAX_BYTES);
  if (context.signal.aborted) throw new Error('cancelled');
  if (!input.ok) return input.reason === 'body-too-large' ? large : invalid;
  const target = current();
  if (!target) return invalid;
  const decoded = decodeCalculationCommand(input.bytes);
  const encode = (reply: CalculationReply): HandlerReply => {
    const bytes = encodeCalculationReply(reply);
    return bytes ? { ok: true, bytes } : invalid;
  };
  const writerToken = decoded?.command.writerToken ?? 0;
  const contentDigest = decoded
    ? createHash('sha256').update(decoded.content).digest('hex')
    : '0'.repeat(64);
  const refuse = (code: CalculationFailureCode) => {
    const live = current();
    if (!live) return invalid;
    return encode({
      ok: false,
      code,
      revision: live.writer.revision,
      resultSequence: live.sequence,
      writerToken,
      contentDigest,
    });
  };
  if (!decoded) return refuse('malformed');
  const { request, generation } = decoded.command;
  const { writer } = target;
  if (generation !== target.generation) return refuse('generation-mismatch');
  if (target.token !== undefined && target.token !== writerToken)
    return refuse('writer-token-mismatch');
  if (!target.ready) return refuse('unavailable');
  if (context.revision !== writer.revision || request.revision !== context.revision)
    return refuse('revision-mismatch');
  const state = target.acquire(writerToken);
  if (!state) return refuse('unavailable');
  const engine = (state.state.calculation ??= new WriterCalculation(writer, state.ledger));
  // Supply time and a new seed once per authorized calculation. A retry
  // inside that calculation has the same inputs (ECMA-376 Part 1, 18.17.7.267
  // and 18.17.7.268). No workbook content selects or reads the seed.
  const seed = globalThis.crypto.getRandomValues(new Uint32Array(1))[0]!;
  const work = engine.run(request, new GraphBudget({}, context.signal), Date.now(), seed);
  try {
    for (;;) {
      if (context.signal.aborted) throw new Error('cancelled');
      const live = current();
      if (!live || live.writer !== writer) return invalid;
      if (context.revision !== writer.revision) return refuse('revision-mismatch');
      if (!live.ready) return refuse('unavailable');
      const step = work.next();
      if (!step.done) {
        // Let the transport deliver cancellation and priority edits.
        await setImmediate();
        continue;
      }
      if (!step.value.ok) return refuse(step.value.code);
      const { result, run, counts, diagnostic } = step.value;
      return encode({
        ok: true,
        revision: result.identity.revision,
        resultSequence: result.sequence,
        generation,
        writerToken,
        contentDigest,
        run,
        counts,
        diagnostic,
      });
    }
  } finally {
    work.return({ ok: false, code: 'cancelled' });
  }
}
