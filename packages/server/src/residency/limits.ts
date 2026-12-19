/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The residency profile (design section 6, "Storage", "Lifetime" and "Memory accounting"). These are
// the proposed limits of the initial acceptance profile, not measured values. Only trusted
// configuration can lower them. Nothing here reads a workbook setting.
import { isCount } from './types.ts';

const MiB = 1024 * 1024;
const GiB = 1024 * MiB;

export interface ResidencyProfile {
  /** Resident workers, including launching, idle and terminating workers. */
  readonly workerSlots: number;
  /** Active workbook storage regions. */
  readonly activeSessions: number;
  /** Idle (compacted) workbook storage regions. */
  readonly idleSessions: number;
  /** Bytes for input, scratch files, journal, checkpoint and compaction copies of one active session. */
  readonly activeStorageBytes: number;
  /** Bytes for one compacted idle session. */
  readonly idleStorageBytes: number;
  /** Bytes for the one temporary save. */
  readonly saveSlotBytes: number;
  /** The global storage limit. Active, idle and save regions must fit together. */
  readonly totalStorageBytes: number;
  /** A resident worker without work is evicted after this time. */
  readonly idleWorkerTimeoutMs: number;
  /** A stored idle session is handed off and released after this time. */
  readonly idleRetentionMs: number;
  /** Distinct pinned revisions per worker, including readers and pending publication. */
  readonly maxPinnedRevisions: number;
  /** Readers that share one pinned revision. */
  readonly maxReadersPerPin: number;
  /** Open work leases per session: eight edit batches, one running and one pending calculation. */
  readonly maxPendingWork: number;
  /** Open storage handles per resident session. */
  readonly maxStorageHandles: number;
  /** Saves that wait for the one save slot. */
  readonly maxQueuedSaves: number;
  /** The largest single read, write or copy chunk. Bounds every temporary buffer. */
  readonly ioChunkBytes: number;
  /** Worker losses at one revision before the session is quarantined. */
  readonly maxLossesPerRevision: number;
}

/**
 * The design profile. The idle retention interval is not settled by the design ("the agreed
 * retention interval"). One hour is a placeholder that trusted configuration can lower.
 */
export const DESIGN_RESIDENCY_PROFILE: ResidencyProfile = Object.freeze({
  workerSlots: 2,
  activeSessions: 2,
  idleSessions: 4,
  activeStorageBytes: GiB,
  idleStorageBytes: 256 * MiB,
  saveSlotBytes: GiB,
  totalStorageBytes: 4 * GiB,
  idleWorkerTimeoutMs: 5 * 60 * 1000,
  idleRetentionMs: 60 * 60 * 1000,
  maxPinnedRevisions: 2,
  maxReadersPerPin: 16,
  maxPendingWork: 10,
  maxStorageHandles: 4,
  maxQueuedSaves: 2,
  ioChunkBytes: MiB,
  maxLossesPerRevision: 2,
});

const KEYS = Object.keys(DESIGN_RESIDENCY_PROFILE) as (keyof ResidencyProfile)[];

/** Resources that the host measured. The profile uses the lower of configured and available. */
export interface AvailableResources {
  readonly storageBytes?: number;
}

export type ProfileResult =
  | { readonly ok: true; readonly profile: ResidencyProfile }
  | {
      readonly ok: false;
      readonly reason: 'invalid-profile' | 'profile-raises-limit';
      readonly field: keyof ResidencyProfile | 'storage';
    };

function product(a: number, b: number): number | null {
  const p = a * b;
  return Number.isSafeInteger(p) ? p : null;
}

/** The bytes that the fixed regions need: active, idle and one save slot. */
export function regionBytes(profile: ResidencyProfile): number | null {
  const active = product(profile.activeSessions, profile.activeStorageBytes);
  const idle = product(profile.idleSessions, profile.idleStorageBytes);
  if (active === null || idle === null) return null;
  const sum = active + idle + profile.saveSlotBytes;
  return Number.isSafeInteger(sum) ? sum : null;
}

/**
 * Applies trusted lower limits to a base profile. Refuses a raised limit, a nonpositive value and a
 * layout that does not fit the global storage limit. Unknown fields are refused, so a typo cannot
 * silently keep a default.
 */
export function resolveResidencyProfile(
  lower: Partial<Record<string, unknown>> = {},
  available: AvailableResources = {},
  base: ResidencyProfile = DESIGN_RESIDENCY_PROFILE
): ProfileResult {
  const out: Record<string, number> = {};
  for (const key of KEYS) {
    const limit = base[key];
    if (!isCount(limit) || limit === 0) return { ok: false, reason: 'invalid-profile', field: key };
    out[key] = limit;
  }
  for (const key of Object.keys(lower)) {
    if (!(KEYS as string[]).includes(key)) {
      return { ok: false, reason: 'invalid-profile', field: key as keyof ResidencyProfile };
    }
    const field = key as keyof ResidencyProfile;
    const value = lower[key];
    if (!isCount(value) || value === 0) return { ok: false, reason: 'invalid-profile', field };
    if (value > base[field]) return { ok: false, reason: 'profile-raises-limit', field };
    out[field] = value;
  }
  if (available.storageBytes !== undefined) {
    if (!isCount(available.storageBytes)) {
      return { ok: false, reason: 'invalid-profile', field: 'storage' };
    }
    out.totalStorageBytes = Math.min(out.totalStorageBytes, available.storageBytes);
  }
  const profile = Object.freeze(out as unknown as ResidencyProfile);
  if (profile.idleStorageBytes > profile.activeStorageBytes) {
    return { ok: false, reason: 'invalid-profile', field: 'idleStorageBytes' };
  }
  if (profile.ioChunkBytes > profile.idleStorageBytes) {
    return { ok: false, reason: 'invalid-profile', field: 'ioChunkBytes' };
  }
  const need = regionBytes(profile);
  if (need === null || need > profile.totalStorageBytes) {
    return { ok: false, reason: 'invalid-profile', field: 'storage' };
  }
  return { ok: true, profile };
}
