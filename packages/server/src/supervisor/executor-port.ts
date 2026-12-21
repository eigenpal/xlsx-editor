/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The resident executor port of the supervisor (design section 6: "Run each resident workbook in
 * a disposable child process" and "Apply a hard process-group memory limit and CPU quota before
 * accepting bytes"). The port is the public surface of the isolation owner's resident mode,
 * with its own types: `startResident`, `forgetJob`, `reap`, and on each worker `ready`,
 * `outcome`, `state`, `record`, `transportLink`, `begin`, `close` and `enforceCancel`.
 * `LinuxExecutor` and its `ResidentWorker` satisfy it as they are (see `linux-port.ts`). Tests
 * supply a double.
 *
 * The port carries no proof check. The supervisor checks each proof with the isolation owner's
 * own `isExecutorProof`, so a port cannot vouch for a worker. Every figure comes from readings
 * outside the worker group. The supervisor passes no status flag in.
 */
import type {
  BeginRequest,
  OperationRecord,
  OperationRefusal,
  OperationScope,
  ReapCode,
  RefusalCode,
  ResidentOutcome,
  ResidentRecord,
  ResidentState,
  Result,
} from '../isolation/index';
import type { ProvenIsolation } from '../isolation/proof';
import type { ByteLink } from '../transport/link';

export type {
  BeginRequest,
  OperationRecord,
  OperationRefusal,
  OperationScope,
  ReapCode,
  ResidentOutcome,
  ResidentRecord,
};

/** The members of one resident worker that the supervisor uses. */
export interface ResidentWorkerPort {
  /** Resolves after the verified release, with the live proof that only the executor issues. */
  readonly ready: Promise<Result<ProvenIsolation, RefusalCode>>;
  readonly outcome: Promise<ResidentOutcome>;
  readonly state: ResidentState;
  /** A frozen copy: numbers and codes only. */
  readonly record: ResidentRecord;
  /** Once, after `ready`. The link lives as long as the worker. */
  transportLink(): ByteLink | null;
  begin(request: BeginRequest): Promise<Result<OperationScope, OperationRefusal>>;
  /** A requested close. Finite. A busy worker is killed and its operation settles `interrupted`. */
  close(): Promise<ResidentOutcome>;
  /**
   * Applies the executor's own cancellation deadline now. The executor kills with
   * `cancel-timeout` only for a cancellation that it sent and that has no acknowledgement by its
   * own deadline. `pending`: that deadline is still ahead, and the executor kills at it.
   * `stopping`: the worker stops or ended for the executor's reason. `none`: no cancellation
   * waits.
   */
  enforceCancel(): CancelVerdict;
}

/** The answer of `enforceCancel`. */
export type CancelVerdict = 'stopping' | 'pending' | 'none';

export interface ResidentExecutorPort {
  /** `mode` selects a branch of the trusted payload. The supervisor takes it from its limits. */
  startResident(spec: { readonly mode: number }): Result<ResidentWorkerPort, RefusalCode>;
  /** Frees the ledger entry of a terminal job. False while an operation of the job runs. */
  forgetJob(job: number): boolean;
  /** Removes leftovers of the namespace except live workers. `clean` frees held slots. */
  reap(): Promise<ReapCode>;
}

/** Operation statuses that end through the worker loss path. */
export const LOSS_STATUSES: ReadonlySet<OperationRecord['status']> = new Set([
  'budget-exceeded',
  'interrupted',
  'memory-limit',
  'worker-lost',
]);
