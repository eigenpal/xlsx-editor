/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lifecycle callbacks that the parent supervisor supplies. Residency launches nothing and starts
// no process. It reserves resources, calls a hook and checks the outcome. A hook receives a storage
// handle that is revoked when the hook settles. A hook that throws counts as a failed outcome. No
// hook can disable a check.
import type { Extent, RegionAccess } from './storage-ledger.ts';
import type { ResidencyReason, RevisionId, SessionId, TenantId, WorkbookId } from './types.ts';

/** A verified durable checkpoint. The extent is relative to the region that holds it. */
export interface CheckpointRecord {
  /** The logical edit revision that the checkpoint contains. */
  readonly revision: RevisionId;
  /** The logical revision from which the retained journal replays. At most `revision`. */
  readonly replayBoundary: number;
  readonly extent: Extent;
  /** Lowercase hexadecimal SHA-256 of the extent bytes. */
  readonly sha256: string;
}

interface HookContext {
  /** The run-local ordinal of the residency action. Opaque and never an authority. */
  readonly action: number;
  readonly tenant: TenantId;
  readonly workbook: WorkbookId;
  readonly session: SessionId;
  /**
   * The run-local number of the worker launch that this hook concerns. Zero when no worker has
   * launched for the session yet. A launch hook receives a new number. The isolation owner passes
   * it back to `reportWorkerLost` and `confirmReclaimed`, so a late report cannot touch a later worker.
   */
  readonly launch: number;
}

export interface LaunchContext extends HookContext {
  /** `new`: no state yet. `restore`: after eviction. `recover`: after worker loss. */
  readonly mode: 'new' | 'restore' | 'recover';
  /** The active region. A new session streams its input here before the worker starts. */
  readonly storage: RegionAccess;
  /** For `restore`, the checkpoint copied into the active region. Otherwise the last known one. */
  readonly checkpoint: CheckpointRecord | null;
  /**
   * `new` only: adopts the input that the hook streamed into `storage` as the session's first
   * durable checkpoint, so `recover` after a worker loss can reload it. Residency reads the
   * extent back and checks its digest before it records it; the claim alone proves nothing.
   * Once per launch, before the hook returns. Resolves `null` when adopted, else the reason.
   */
  readonly adoptInput?: (
    record: CheckpointOutcome,
    /** Checked before each read back: true stops the check, and the input is not adopted. */
    stop?: () => boolean
  ) => Promise<ResidencyReason | null>;
}

export type LaunchOutcome =
  /** The worker runs. `isolationVerified` must be `true`, or the worker is stopped and refused. */
  | { readonly kind: 'launched'; readonly isolationVerified: boolean }
  /**
   * No worker runs. `reclaimed` is `true` only when every process and resource is reclaimed.
   * `overBudget`: the worker loaded the checkpoint past its budgets. A restore then counts a loss
   * at the checkpoint revision, and a recovery one more at the revision of its loss, as a worker
   * loss does, toward quarantine.
   */
  | { readonly kind: 'failed'; readonly reclaimed: boolean; readonly overBudget?: boolean };

export interface CheckpointContext extends HookContext {
  /** The active region. The worker's durable checkpoint must be inside it. */
  readonly storage: RegionAccess;
  /** The largest checkpoint that the idle region can hold. */
  readonly limitBytes: number;
}

export type CheckpointOutcome =
  | {
      readonly kind: 'durable';
      readonly revision: number;
      readonly replayBoundary: number;
      readonly extent: Extent;
      readonly sha256: string;
    }
  | { readonly kind: 'failed' };

export interface ExitContext extends HookContext {
  readonly reason: 'evict' | 'close' | 'isolation-unverified';
}

/** `reclaimed` only after the process exited and its tokens, handles and temporary files are gone. */
export type ExitOutcome = { readonly kind: 'reclaimed' } | { readonly kind: 'unconfirmed' };

export interface HandoffContext extends HookContext {
  readonly reason: 'close' | 'expire';
  /** Read access to the region that holds the durable state. */
  readonly storage: RegionAccess;
  readonly checkpoint: CheckpointRecord | null;
}

/** `handed-off` confirms that releasing the storage loses no acknowledged edit. */
export type HandoffOutcome = { readonly kind: 'handed-off' } | { readonly kind: 'refused' };

export interface ResidencyHooks {
  launch(context: LaunchContext): Promise<LaunchOutcome>;
  checkpoint(context: CheckpointContext): Promise<CheckpointOutcome>;
  exit(context: ExitContext): Promise<ExitOutcome>;
  handoff(context: HandoffContext): Promise<HandoffOutcome>;
}
