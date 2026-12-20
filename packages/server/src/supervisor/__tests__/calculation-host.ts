/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * A synthetic `calculate` handler for supervisor tests (server task 3.7). It evaluates nothing: it
 * decodes the calculation command, records what it saw, can wait until the test releases it, and
 * answers with one fixed calculation reply that the test can shape. Trusted, in-process and small.
 */
import { createHash } from 'node:crypto';
import { collectBody } from '../../transport/incoming';
import type { CalculationRequest } from '../../workbook-calculation/request/types';
import { validateCalculationRequest } from '../../workbook-calculation/request/validate';
import {
  CALCULATION_COMMAND_MAX_BYTES,
  calculationIdentity,
  decodeCalculationCommand,
} from '../../workbook-wire/calculate';
import {
  type CalculationReply,
  type CalculationReplySuccess,
  encodeCalculationReply,
} from '../../workbook-wire/calculation-reply';
import type { CapsuleHandlers, HandlerReply } from '../capsule';

export const sha256 = async (bytes: Uint8Array): Promise<Uint8Array> =>
  new Uint8Array(createHash('sha256').update(bytes).digest());

/** What the handler saw for one command. */
export interface SeenCommand {
  readonly revision: number;
  readonly writerToken: number;
  readonly generation: string;
  readonly contentDigest: string;
  readonly scope: string;
}

/** The facts of one command that a test can use to shape its reply. */
export interface CommandFacts extends SeenCommand {
  /** The next result sequence of this handler. */
  readonly sequence: number;
}

export type Shape = (facts: CommandFacts) => CalculationReply | 'raw-invalid' | Uint8Array;

/** One explicit manual request at `revision`. */
export function manual(
  revision: number,
  scope: CalculationRequest['scope'] = { kind: 'workbook' },
  job: CalculationRequest['job'] = 'explicit'
): CalculationRequest {
  const read = validateCalculationRequest({ revision, job, mode: 'manual', scope });
  if (!read.ok) throw new Error(read.code);
  return read.request;
}

export const success = (facts: CommandFacts): CalculationReplySuccess => ({
  ok: true,
  revision: facts.revision,
  resultSequence: facts.sequence,
  generation: facts.generation,
  writerToken: facts.writerToken,
  contentDigest: facts.contentDigest,
  run: 'dirty',
  counts: {
    current: 2,
    errors: 1,
    unsupported: 0,
    missing: 0,
    participants: 0,
    evaluations: 2,
    passes: 1,
    steps: 6,
    visits: 9,
    invalidated: 2,
    reused: 0,
    held: 0,
  },
  diagnostic: null,
});

/** A synthetic calculation handler that each worker of a host shares. */
export function calculationWorker() {
  const seen: SeenCommand[] = [];
  let sequence = 0;
  let shape: Shape = success;
  let held: { release: () => void; promise: Promise<void> } | null = null;
  let started = 0;
  let aborted = 0;

  async function calculate(context: {
    readonly revision: number;
    readonly body: import('../../transport/incoming').IncomingBody;
    readonly signal: AbortSignal;
  }): Promise<HandlerReply> {
    const read = await collectBody(context.body, CALCULATION_COMMAND_MAX_BYTES);
    if (!read.ok) return { ok: false, reason: 'invalid' };
    const decoded = decodeCalculationCommand(read.bytes);
    if (decoded === null || decoded.command.request.revision !== context.revision)
      return { ok: false, reason: 'invalid' };
    const identity = await calculationIdentity(decoded.content, sha256);
    if (identity === null) return { ok: false, reason: 'invalid' };
    const { command } = decoded;
    const facts = {
      revision: command.request.revision,
      writerToken: command.writerToken,
      generation: command.generation,
      contentDigest: identity.contentDigest,
      scope: command.request.scope.kind,
    };
    seen.push(facts);
    started++;
    const gate = held;
    if (gate !== null) {
      await new Promise<void>((resolve, reject) => {
        const stop = () => {
          aborted++;
          reject(new Error('cancelled'));
        };
        if (context.signal.aborted) return stop();
        context.signal.addEventListener('abort', stop, { once: true });
        void gate.promise.then(() => {
          context.signal.removeEventListener('abort', stop);
          resolve();
        });
      });
    }
    const out = shape({ ...facts, sequence: sequence + 1 });
    if (out === 'raw-invalid') return { ok: true, bytes: new Uint8Array(8) };
    if (out instanceof Uint8Array) return { ok: true, bytes: out };
    const bytes = encodeCalculationReply(out);
    if (bytes === null) throw new Error('reply does not encode');
    if (out.ok) sequence = out.resultSequence;
    return { ok: true, bytes };
  }

  return {
    seen,
    get started() {
      return started;
    },
    get aborted() {
      return aborted;
    },
    /** Sets how the next replies look. */
    shape(next: Shape) {
      shape = next;
    },
    /** Makes each next command wait until `release`. */
    hold() {
      let release!: () => void;
      const promise = new Promise<void>((resolve) => {
        release = resolve;
      });
      held = { release, promise };
      return () => {
        held = null;
        release();
      };
    },
    handlers: (): Partial<CapsuleHandlers> => ({ calculate }),
  };
}
