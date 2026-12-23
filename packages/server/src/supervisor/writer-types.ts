/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import type { WriteReply, WireReceipt, WireChange } from '../workbook-wire/write';
import type { OpenSummary } from '../workbook/protocol';
import type { SessionKeyInput } from './supervisor-types';
import type { SupervisorRefusal } from './codes';
import type { RefusalReason } from '../admission/codes';

export type WriterAnswer =
  | Extract<WriteReply, { kind: 'duplicate' | 'refused' }>
  | {
      readonly kind: 'committed';
      readonly receipt: WireReceipt;
      readonly change: WireChange;
      readonly selection: Uint8Array | null;
    };
export interface WriteRequest extends SessionKeyInput {
  readonly request: number; // unique transport request, not the user command requestId, same counter as views
  readonly generation: string; // 32 hex characters, given to host as supervisor.open().value.writerGeneration
  readonly bytes: Uint8Array; // user command exact raw, contains its own requestId & baseRevision
  readonly signal: AbortSignal;
  readonly checkExecution: () => boolean;
  readonly checkCommit: () => boolean;
}
export type WriteResult =
  | { readonly ok: true; readonly answer: WriterAnswer; readonly summary: OpenSummary }
  | {
      readonly ok: false;
      readonly reason:
        | SupervisorRefusal
        | 'uncertain'
        | 'write-failed'
        | 'cpu-budget'
        | 'elapsed-budget'
        | 'cpu-limit'
        | 'memory-limit';
      readonly admission?: RefusalReason;
    }
  | {
      readonly ok: false;
      readonly reason: 'write-capacity';
      /**
       * The durable revision of the refusal. The worker replayed the journal to it and found no
       * receipt of the command, so no earlier copy of the command is durable.
       */
      readonly revision: number;
      readonly admission?: undefined;
    };
