/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The internal session record of the residency owner and small pure helpers over it.
import type { CheckpointRecord } from './hooks.ts';
import type { ResidencyProfile } from './limits.ts';
import type { SessionKey } from './manager-types.ts';
import type { RegionKind } from './region-store.ts';
import type { SaveGrant } from './save-slot.ts';
import type { RegionAccess, Reservation } from './storage-ledger.ts';
import { revisionId, type ResidencyStep, type RevisionId, type SessionPhase } from './types.ts';

export type ReclaimTarget = 'stored' | 'detached' | 'removed';

export interface SessionRecord {
  readonly key: SessionKey;
  phase: SessionPhase;
  slot: boolean;
  active: Reservation | null;
  idle: Reservation | null;
  /** A worker process may exist: set at launch-begin, cleared when its slot work ends. */
  worker: boolean;
  /** The number of the latest launch. Loss and reclamation reports must name it. */
  launch: number;
  /** The launch whose reclamation is still unconfirmed, else zero. */
  reclaimLaunch: number;
  /** A save grant whose access is revoked and whose slot release is pending. */
  releasingSave: SaveGrant | null;
  checkpoint: CheckpointRecord | null;
  /** Changes on every launch and loss. Leases from an older incarnation are stale. */
  incarnation: number;
  work: number;
  pins: Map<RevisionId, number>;
  lastUsedMs: number;
  lost: { reclaimed: boolean } | null;
  reclaimTarget: ReclaimTarget | null;
  lossRevision: number;
  lossCount: number;
  lastStep: ResidencyStep;
  handles: Set<RegionAccess>;
  save: SaveGrant | null;
}

/** The region length that the profile requires for a kind. */
export function sizeOf(profile: ResidencyProfile, kind: RegionKind): number {
  if (kind === 'save') return profile.saveSlotBytes;
  return kind === 'active' ? profile.activeStorageBytes : profile.idleStorageBytes;
}

/** Counts one loss at a revision. Losses at an earlier revision no longer count. */
export function countLoss(rec: SessionRecord, reported: unknown): void {
  const revision = revisionId(reported) ?? 0;
  if (revision !== rec.lossRevision) {
    rec.lossRevision = revision;
    rec.lossCount = 0;
  }
  rec.lossCount++;
}

/** True when the losses at this checkpoint revision reached the limit. */
export function quarantined(rec: SessionRecord, revision: number, max: number): boolean {
  return rec.lossRevision === revision && rec.lossCount >= max;
}

/** Reads the loss signal again after an await. A hook can report a loss while a flow waits. */
export function lostOf(rec: SessionRecord): { reclaimed: boolean } | null {
  return rec.lost;
}

export const PHASES: readonly SessionPhase[] = [
  'activating',
  'resident',
  'evicting',
  'stored',
  'restoring',
  'detached',
  'reclaiming',
  'closing',
];

/** A new record of an activating session that holds nothing yet. */
export function newSessionRecord(
  key: SessionKey,
  incarnation: number,
  nowMs: number
): SessionRecord {
  return {
    key: Object.freeze({ ...key }),
    phase: 'activating',
    slot: false,
    active: null,
    idle: null,
    checkpoint: null,
    incarnation,
    work: 0,
    pins: new Map(),
    lastUsedMs: nowMs,
    worker: false,
    launch: 0,
    reclaimLaunch: 0,
    releasingSave: null,
    lost: null,
    reclaimTarget: null,
    lossRevision: 0,
    lossCount: 0,
    lastStep: 'activate-begin',
    handles: new Set(),
    save: null,
  };
}

/** True when the record belongs to the owner (`workbook` absent: any workbook of the tenant). */
export function ownedBy(
  rec: SessionRecord,
  owner: { readonly tenant: number; readonly workbook?: number }
): boolean {
  if (rec.key.tenant !== owner.tenant) return false;
  return owner.workbook === undefined || rec.key.workbook === owner.workbook;
}
