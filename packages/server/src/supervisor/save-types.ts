/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * An internal request for a file copy. The caller provides a bound for the
 * entire output and keeps the signal live until the last byte is consumed.
 */
import type { RefusalReason } from '../admission/codes';
import type { CopyFailure, CopyKind, CopyOffer, SavedHeader } from '../workbook-wire/save-types';
import type { SupervisorRefusal } from './codes';
import type { CopyDelivery } from './save-delivery';
import type { SessionKeyInput } from './supervisor-types';

export interface SaveRequest extends SessionKeyInput {
  readonly request: number;
  readonly revision: number;
  readonly generation: string;
  readonly kind: Exclude<CopyKind, 'after-calculation'>;
  readonly unattended: boolean;
  readonly maxOutputBytes: number;
  readonly signal: AbortSignal;
  readonly checkExecution: () => boolean;
  readonly checkPublication: () => boolean;
  readonly checkDelivery: () => boolean;
}

/** The host accepts a file only after the iterator ends normally. */
export type SaveResult =
  | { readonly ok: true; readonly header: SavedHeader; readonly delivery: CopyDelivery }
  | {
      readonly ok: false;
      readonly reason:
        | SupervisorRefusal
        | CopyFailure
        | 'save-capacity'
        | 'cpu-budget'
        | 'elapsed-budget'
        | 'cpu-limit'
        | 'memory-limit';
      readonly admission?: RefusalReason;
      readonly offers?: readonly CopyOffer[];
    };

/**
 * Private to the supervisor and its save coordinator, never a host input: the admission content
 * of one save, the bound of its reply (header and file) and the consumer that streams the reply
 * into the unpublished slot.
 */
export interface SaveIntent {
  readonly content: string;
  readonly replyMaxBytes: number;
  readonly stream: NonNullable<import('./runner').OperationRequest['onReply']>;
}
