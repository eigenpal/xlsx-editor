/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Work limits, retention and time for the host authority.
 *
 * The host sets these values. A request never supplies a count, a size or a time that the
 * authority uses as a loop bound or an allocation size: each input is checked against a limit
 * here before the authority reads it.
 */

/** Upper bounds on the records that one authority instance keeps. */
export interface AuthorityLimits {
  /** Length of a host identity, a job key or a digest. */
  readonly maxIdentityLength: number;
  /** Longest time between the issue of a grant and its expiry. */
  readonly maxGrantLifetimeMs: number;
  readonly maxGrantsPerTenant: number;
  readonly maxSourcesPerScope: number;
  /** Live decisions under one grant. Each decision holds its snapshot references. */
  readonly maxDecisionsPerGrant: number;
  readonly maxColumnsPerSnapshot: number;
  readonly maxRowsPerSnapshot: number;
  /** Versions of one source that the authority keeps at the same time, pinned or not. */
  readonly maxVersionsPerSource: number;
  /** Live jobs and expired job keys of one tenant, counted together. */
  readonly maxJobsPerTenant: number;
  /** Tenants with any registration. A tenant frees its slot only at `disposeTenant`. */
  readonly maxTenants: number;
  readonly maxDocumentsPerTenant: number;
  readonly maxSourcesPerTenant: number;
}

/** How long the authority keeps records that no live work needs. The host owns these values. */
export interface RetentionPolicy {
  /** A superseded snapshot version stays readable for this time after its replacement. */
  readonly snapshotRecoveryWindowMs: number;
  /** Superseded versions per source that stay readable inside the recovery window. */
  readonly retainSupersededVersions: number;
  /** A finished job keeps its identity for this time, so a retry gets the same job. */
  readonly jobRetentionMs: number;
  /**
   * After `jobRetentionMs`, the job's key stays known as expired for this further time. A retry
   * with that key gets `job-expired`, which requires a resynchronization.
   */
  readonly jobKeyRetentionMs: number;
  /** A revoked or expired grant keeps its refusal code for this time, then becomes unknown. */
  readonly endedGrantRetentionMs: number;
}

export const DEFAULT_AUTHORITY_LIMITS: AuthorityLimits = Object.freeze({
  maxIdentityLength: 128,
  maxGrantLifetimeMs: 24 * 60 * 60 * 1000,
  maxGrantsPerTenant: 1024,
  maxSourcesPerScope: 64,
  maxDecisionsPerGrant: 256,
  maxColumnsPerSnapshot: 16_384,
  maxRowsPerSnapshot: 1_048_576,
  maxVersionsPerSource: 8,
  maxJobsPerTenant: 1024,
  maxTenants: 1024,
  maxDocumentsPerTenant: 4096,
  maxSourcesPerTenant: 1024,
});

export const DEFAULT_RETENTION_POLICY: RetentionPolicy = Object.freeze({
  snapshotRecoveryWindowMs: 15 * 60 * 1000,
  retainSupersededVersions: 1,
  jobRetentionMs: 24 * 60 * 60 * 1000,
  jobKeyRetentionMs: 7 * 24 * 60 * 60 * 1000,
  endedGrantRetentionMs: 60 * 60 * 1000,
});

/** The time source. The host injects it. The authority never reads a wall clock by itself. */
export interface AuthorityClock {
  now(): number;
}

function positiveInteger(name: string, value: number, allowZero: boolean): number {
  if (!Number.isSafeInteger(value) || value < (allowZero ? 0 : 1)) {
    throw new RangeError(
      `Authority setting ${name} must be a ${allowZero ? 'non-negative' : 'positive'} safe integer.`
    );
  }
  return value;
}

export function resolveLimits(overrides: Partial<AuthorityLimits> | undefined): AuthorityLimits {
  const merged: AuthorityLimits = { ...DEFAULT_AUTHORITY_LIMITS, ...overrides };
  for (const key of Object.keys(DEFAULT_AUTHORITY_LIMITS) as (keyof AuthorityLimits)[]) {
    positiveInteger(key, merged[key], false);
  }
  return Object.freeze(merged);
}

export function resolveRetention(overrides: Partial<RetentionPolicy> | undefined): RetentionPolicy {
  const merged: RetentionPolicy = { ...DEFAULT_RETENTION_POLICY, ...overrides };
  for (const key of Object.keys(DEFAULT_RETENTION_POLICY) as (keyof RetentionPolicy)[]) {
    positiveInteger(key, merged[key], true);
  }
  return Object.freeze(merged);
}

/**
 * Reads the injected clock and fails closed. A clock that throws, a time that is not a finite,
 * non-negative number, or a time that runs backwards from the last reading gives `null`, and the
 * caller refuses with `clock-invalid`.
 */
export class MonotonicReader {
  private last = 0;

  constructor(private readonly clock: AuthorityClock) {}

  read(): number | null {
    let now: unknown;
    try {
      now = this.clock.now();
    } catch {
      // A failing host clock is an invalid clock: a typed refusal, never a thrown error.
      return null;
    }
    if (typeof now !== 'number' || !Number.isFinite(now) || now < 0 || now < this.last) {
      return null;
    }
    this.last = now;
    return now;
  }
}
