/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The public shapes of the residency owner: keys, leases, observations and options.
import type { ResidencyHooks } from './hooks.ts';
import type { ResidencyProfile } from './limits.ts';
import type { LedgerCounters, RegionAccess, StorageLedger } from './storage-ledger.ts';
import type {
  ResidencyReason,
  ResidencyResult,
  ResidencyStep,
  SessionId,
  SessionPhase,
  TenantId,
  WorkbookId,
} from './types.ts';

export interface SessionKey {
  readonly tenant: TenantId;
  readonly workbook: WorkbookId;
  readonly session: SessionId;
}

export interface ResidencyEvent {
  readonly action: number;
  readonly step: ResidencyStep;
  readonly reason: ResidencyReason | null;
  readonly residentWorkers: number;
  readonly chargedBytes: number;
}

export interface ResidencyCounters {
  readonly actions: number;
  readonly residentWorkers: number;
  readonly peakResidentWorkers: number;
  readonly sessions: Readonly<Record<SessionPhase, number>>;
  readonly activationsNew: number;
  readonly activationsRestore: number;
  readonly activationsRecover: number;
  readonly launches: number;
  readonly launchFailures: number;
  readonly evictionsStarted: number;
  readonly evictionsCompleted: number;
  readonly evictionsFailed: number;
  readonly expirations: number;
  readonly closes: number;
  readonly workerLosses: number;
  /** Planned stops of a sound resident worker. Never a loss, never toward quarantine. */
  readonly workerDiscards: number;
  readonly savesGranted: number;
  readonly savesQueued: number;
  readonly savesReleased: number;
  readonly hookFailures: number;
  /** Events sent to the sink, including attempts that fail. */
  readonly diagnosticEvents: number;
  readonly diagnosticFailures: number;
  readonly refusals: Readonly<Partial<Record<ResidencyReason, number>>>;
  readonly storage: LedgerCounters;
}

/** What the owner holds for one session. No identity and no data. */
export interface SessionView {
  readonly phase: SessionPhase;
  readonly holdsWorkerSlot: boolean;
  readonly holdsActiveRegion: boolean;
  readonly holdsIdleRegion: boolean;
  readonly openWork: number;
  readonly pinnedRevisions: number;
  readonly saving: boolean;
  readonly hasCheckpoint: boolean;
  readonly lastStep: ResidencyStep;
}

export interface Lease {
  /** Single use. A second release, or a release after worker loss, returns `stale-lease`. */
  release(): ResidencyResult<void>;
}

export interface SaveLease {
  readonly access: RegionAccess;
  readonly outputBoundBytes: number;
  release(): Promise<ResidencyResult<void>>;
}

export interface SweepReport {
  readonly evicted: number;
  readonly expired: number;
  readonly failed: number;
}

export interface ResidencyOptions {
  readonly profile: ResidencyProfile;
  readonly ledger: StorageLedger;
  readonly hooks: ResidencyHooks;
  /** Monotonic milliseconds. Tests supply a manual clock. */
  readonly now: () => number;
  readonly onEvent?: (event: ResidencyEvent) => void;
}
