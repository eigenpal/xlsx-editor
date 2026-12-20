/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The calculation command of an editable session, as the supervisor takes it (server task 3.7;
 * design section 2, step 4, and section 4). The supervisor never reads a workbook, a formula or
 * a value: the request is a validated `CalculationRequest`, and the answer is the fixed reply of
 * the worker (`workbook-wire/calculation-reply.ts`): codes, revisions and aggregate counts only.
 * ECMA-376 is silent on scheduling and publication: design section 1 makes them project
 * decisions.
 */
import type { RefusalReason } from '../admission/codes';
import type { CalculationRequest } from '../workbook-calculation/request/types';
import type {
  CalculationFailureCode,
  CalculationReplySuccess,
} from '../workbook-wire/calculation-reply';
import type { SupervisorRefusal } from './codes';
import type { SessionKeyInput } from './supervisor-types';

export interface CalculateRequest extends SessionKeyInput {
  /** The transport request ordinal, from the same counter as views and writes. */
  readonly request: number;
  /** The writer generation of the open: 32 lowercase hex digits. */
  readonly generation: string;
  /**
   * The request to calculate. The supervisor validates a copy again. Its revision pins the run:
   * it must be the current revision of the session. Only `explicit` work is taken: automatic work
   * has no approval (server task 6.4), and a save calculation belongs to the save path.
   */
  readonly calculation: CalculationRequest;
  readonly signal: AbortSignal;
  /** The host gate of this caller. Only `true` allows. A caller whose gate fails leaves. */
  readonly checkExecution: () => boolean;
}

/** Why a calculation published nothing for this caller, beyond the supervisor refusals. */
export const CALCULATE_FAILURES = [
  /** A write of the session stopped the run, or an edit lane read preempted it too often. */
  'preempted',
  /** The worker refused the request: `calculation` names the code. */
  'calculation-refused',
  /** The worker gave no valid answer, or stopped the run: `calculation` names a known code. */
  'calculation-failed',
  /** The writer lease, the writer token or the writer generation changed. */
  'lease-lost',
  'cpu-budget',
  'elapsed-budget',
  'cpu-limit',
  'memory-limit',
] as const;
export type CalculateFailure = SupervisorRefusal | (typeof CALCULATE_FAILURES)[number];

export type CalculateResult =
  | {
      readonly ok: true;
      readonly reply: CalculationReplySuccess;
      /**
       * The writer lease token of the launch that calculated: `reply.writerToken`, checked equal
       * to the launch. Private to the server: a read of the published result names it, so a
       * recovered writer refuses a cursor of its predecessor. Only the server host receives it.
       */
      readonly writerToken: number;
      /** This caller joined a run of the same request that was in flight: no extra evaluation. */
      readonly joined: boolean;
    }
  | {
      readonly ok: false;
      readonly reason: CalculateFailure;
      /** The code of the worker reply, when there is one. */
      readonly calculation?: CalculationFailureCode;
      readonly admission?: RefusalReason;
    };

/** The plan intent of a calculation: only the coordinator submits one. */
export interface CalculateIntent {
  readonly calculate: true;
  /** The admission content: `calc:` and the content digest. */
  readonly content: string;
}
