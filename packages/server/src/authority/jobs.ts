/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Job identities.
 *
 * A caller names a job by a key for retry detection. The key is scoped to the tenant of the
 * grant, so two tenants with the same key get two different jobs. The authority mints the job
 * identity. A retry with the same key and the same content gets the original job. The same key
 * with any other document, kind, content digest or source list is refused, so a reused key never
 * carries another file's output.
 */

/**
 * Expiry contract. A finished job keeps its record for `jobRetentionMs`. Then `sweep` replaces
 * the record with a key tombstone, and raises the tenant's sequence watermark to the job's
 * sequence. From then on:
 *
 * - A request with the expired key gets `job-expired` for `jobKeyRetentionMs`, whatever its
 *   content. The caller must resynchronize and use a new key. It never gets a new job under the
 *   old key in that window.
 * - Any reference to the expired job identity (`retryOf`, completion, cancellation, delivery)
 *   gets `job-expired` for the life of the tenant, because the identity's sequence is at or below
 *   the watermark. The watermark is one number per tenant, so this needs no per-job memory.
 *
 * After the key tombstone ends, a request that carries only the key is a new job. A caller that
 * can lose a reply for longer than `jobRetentionMs + jobKeyRetentionMs` must send `retryOf`.
 */

import {
  isDigest,
  jobSequence,
  parseJobKey,
  type DocumentId,
  type JobId,
  type JobKey,
  type PrincipalId,
  type SourceId,
  type TenantId,
} from './identity.ts';
import type { AuthorityLimits, RetentionPolicy } from './limits.ts';
import type { PinnedSnapshot } from './records.ts';
import {
  JOB_KINDS,
  accept,
  isMember,
  refuse,
  type AuthorityResult,
  type AuthorityStage,
  type JobKind,
} from './types.ts';

export type JobState = 'admitted' | 'completed' | 'cancelled';

/** What a caller asks to run. */
export interface JobRequest {
  readonly key: string;
  readonly document: DocumentId;
  readonly kind: JobKind;
  /** The SHA-256 digest of the job's input, as the caller computed it. Compared, never trusted. */
  readonly contentDigest: string;
  readonly sources?: readonly SourceId[];
  /** The job identity that an earlier reply gave for this key, when the caller has it. */
  readonly retryOf?: JobId;
}

export interface NormalizedJobRequest {
  readonly key: JobKey;
  readonly document: DocumentId;
  readonly kind: JobKind;
  readonly contentDigest: string;
  /** Sorted, so the same set in another order is the same content. */
  readonly sources: readonly SourceId[];
  readonly retryOf: string | null;
}

/** The authority's answer to a job request. */
export interface JobAdmission {
  readonly job: JobId;
  readonly document: DocumentId;
  readonly kind: JobKind;
  readonly state: JobState;
  /** True when the key and content match an earlier job, which the caller gets again. */
  readonly replay: boolean;
  /** The snapshot versions that the job published from, once it is completed. */
  readonly inputs: readonly PinnedSnapshot[];
}

export interface JobRecord {
  readonly id: JobId;
  readonly tenant: TenantId;
  /** The principal whose grant first admitted the job. A replay never changes it. */
  readonly owner: PrincipalId;
  readonly sequence: number;
  readonly request: NormalizedJobRequest;
  readonly admittedAt: number;
  state: JobState;
  finishedAt: number | null;
  outputDigest: string | null;
  /** The pinned versions of the basis that completed the job. */
  inputs: readonly PinnedSnapshot[];
}

interface JobTombstone {
  readonly sequence: number;
  readonly document: DocumentId;
  readonly expiredAt: number;
}

interface TenantJobs {
  readonly live: Map<JobKey, JobRecord>;
  readonly expired: Map<JobKey, JobTombstone>;
  /** The highest sequence of this tenant's jobs that are no longer live. */
  watermark: number;
}

export interface JobSweep {
  readonly expiredJobs: number;
  readonly forgottenJobKeys: number;
}

export function normalizeJobRequest(
  input: unknown,
  limits: AuthorityLimits
): NormalizedJobRequest | null {
  if (typeof input !== 'object' || input === null) return null;
  const raw = input as Partial<JobRequest>;
  const key = parseJobKey(raw.key, limits.maxIdentityLength);
  if (key === null || typeof raw.document !== 'string') return null;
  if (!isMember(JOB_KINDS, raw.kind) || !isDigest(raw.contentDigest)) return null;
  if (raw.retryOf !== undefined && typeof raw.retryOf !== 'string') return null;
  const rawSources: unknown = raw.sources ?? [];
  if (!Array.isArray(rawSources) || rawSources.length > limits.maxSourcesPerScope) return null;
  const sources = new Set<SourceId>();
  for (const source of rawSources as unknown[]) {
    if (typeof source !== 'string' || sources.has(source as SourceId)) return null;
    sources.add(source as SourceId);
  }
  return Object.freeze({
    key,
    document: raw.document,
    kind: raw.kind,
    contentDigest: raw.contentDigest,
    sources: Object.freeze([...sources].sort()),
    retryOf: raw.retryOf ?? null,
  });
}

function sameContent(a: NormalizedJobRequest, b: NormalizedJobRequest): boolean {
  return (
    a.document === b.document &&
    a.kind === b.kind &&
    a.contentDigest === b.contentDigest &&
    a.sources.length === b.sources.length &&
    a.sources.every((source, i) => source === b.sources[i])
  );
}

export function admissionOf(record: JobRecord, replay: boolean): JobAdmission {
  return Object.freeze({
    job: record.id,
    document: record.request.document,
    kind: record.request.kind,
    state: record.state,
    replay,
    inputs: record.inputs,
  });
}

/** The job records of one authority instance. Never shared between instances. */
export class JobRegistry {
  private readonly tenants = new Map<TenantId, TenantJobs>();
  private readonly byId = new Map<JobId, JobRecord>();
  private sequence = 0;

  /**
   * `onRetire` runs for each record that stops being live (expiry or disposal), so the owner can
   * release the decisions that name the job.
   */
  constructor(
    private readonly limits: AuthorityLimits,
    private readonly onRetire: (record: JobRecord) => void
  ) {}

  hasJob(id: string): boolean {
    return this.byId.has(id as JobId);
  }

  /** The next job sequence number. Sequences are never reused in one authority instance. */
  nextSequence(): number {
    this.sequence += 1;
    return this.sequence;
  }

  private jobsOf(tenant: TenantId): TenantJobs {
    let jobs = this.tenants.get(tenant);
    if (jobs === undefined) {
      jobs = { live: new Map(), expired: new Map(), watermark: 0 };
      this.tenants.set(tenant, jobs);
    }
    return jobs;
  }

  /**
   * Finds the job of the tenant, or refuses. A job identity at or below the tenant's watermark
   * gives `job-expired`. Any other identity that the tenant does not hold gives `job-unknown`,
   * including a live job of another tenant. Neither answer depends on another tenant's records.
   */
  resolve(tenant: TenantId, id: unknown, stage: AuthorityStage): AuthorityResult<JobRecord> {
    if (typeof id !== 'string') return refuse('job-unknown', stage);
    const record = this.byId.get(id as JobId);
    if (record !== undefined && record.tenant === tenant) return accept(record);
    const sequence = jobSequence(id);
    const watermark = this.tenants.get(tenant)?.watermark ?? 0;
    if (sequence !== null && sequence <= watermark) return refuse('job-expired', stage);
    return refuse('job-unknown', stage);
  }

  /**
   * Finds the earlier job for a key, or refuses. A `retryOf` is resolved first: an expired or
   * unknown identity refuses with its own code, even when a newer job now holds the key. An
   * identity of another key, or other content under the same key, gives `job-key-reused`.
   */
  findReplay(tenant: TenantId, request: NormalizedJobRequest): AuthorityResult<JobRecord | null> {
    const jobs = this.tenants.get(tenant);
    const existing = jobs?.live.get(request.key);
    if (request.retryOf !== null) {
      const earlier = this.resolve(tenant, request.retryOf, 'admission');
      if (!earlier.ok) return earlier;
      if (earlier.value !== existing) return refuse('job-key-reused', 'admission');
    }
    if (existing !== undefined) {
      if (!sameContent(existing.request, request)) return refuse('job-key-reused', 'admission');
      return accept(existing);
    }
    if (jobs?.expired.has(request.key)) return refuse('job-expired', 'admission');
    return accept(null);
  }

  add(
    tenant: TenantId,
    owner: PrincipalId,
    request: NormalizedJobRequest,
    id: JobId,
    sequence: number,
    now: number
  ): AuthorityResult<JobRecord> {
    const jobs = this.jobsOf(tenant);
    if (jobs.live.size + jobs.expired.size >= this.limits.maxJobsPerTenant) {
      return refuse('limit-exceeded', 'admission');
    }
    const record: JobRecord = {
      id,
      tenant,
      owner,
      sequence,
      request,
      admittedAt: now,
      state: 'admitted',
      finishedAt: null,
      outputDigest: null,
      inputs: Object.freeze([]),
    };
    jobs.live.set(request.key, record);
    this.byId.set(id, record);
    return accept(record);
  }

  /** Ends a live record and raises the watermark. Keeps a key tombstone when `expiredAt` is set. */
  private retire(jobs: TenantJobs, record: JobRecord, expiredAt: number | null): void {
    this.byId.delete(record.id);
    jobs.live.delete(record.request.key);
    jobs.watermark = Math.max(jobs.watermark, record.sequence);
    this.onRetire(record);
    if (expiredAt !== null) {
      jobs.expired.set(record.request.key, {
        sequence: record.sequence,
        document: record.request.document,
        expiredAt,
      });
    }
  }

  /** Expires finished jobs past `jobRetentionMs` and forgets key tombstones past their window. */
  sweep(now: number, retention: RetentionPolicy): JobSweep {
    let expiredJobs = 0;
    let forgottenJobKeys = 0;
    for (const jobs of this.tenants.values()) {
      for (const record of [...jobs.live.values()]) {
        if (record.finishedAt === null || now - record.finishedAt < retention.jobRetentionMs) {
          continue;
        }
        this.retire(jobs, record, now);
        expiredJobs += 1;
      }
      for (const [key, tombstone] of jobs.expired) {
        if (now - tombstone.expiredAt < retention.jobKeyRetentionMs) continue;
        jobs.expired.delete(key);
        forgottenJobKeys += 1;
      }
    }
    return { expiredJobs, forgottenJobKeys };
  }

  /**
   * Removes every job and key tombstone of a disposed document. Its job identities then give
   * `job-expired`, so a caller resynchronizes and finds the document gone. Gives the count.
   */
  disposeDocument(tenant: TenantId, document: DocumentId): number {
    const jobs = this.tenants.get(tenant);
    if (jobs === undefined) return 0;
    let removed = 0;
    for (const record of [...jobs.live.values()]) {
      if (record.request.document !== document) continue;
      this.retire(jobs, record, null);
      removed += 1;
    }
    for (const [key, tombstone] of jobs.expired) {
      if (tombstone.document !== document) continue;
      jobs.expired.delete(key);
      removed += 1;
    }
    return removed;
  }

  /**
   * Cancels each admitted job of the tenant that reads a disposed source. No grant can name the
   * source again, so such a job could never complete. Cancelled, it expires on the normal
   * schedule and frees its slot. Gives the count.
   */
  cancelForSource(tenant: TenantId, source: SourceId, now: number): number {
    let cancelled = 0;
    for (const record of this.tenants.get(tenant)?.live.values() ?? []) {
      if (record.state !== 'admitted' || !record.request.sources.includes(source)) continue;
      record.state = 'cancelled';
      record.finishedAt = now;
      cancelled += 1;
    }
    return cancelled;
  }

  /** Removes every record of a disposed tenant, including its watermark. Gives the count. */
  disposeTenant(tenant: TenantId): number {
    const jobs = this.tenants.get(tenant);
    if (jobs === undefined) return 0;
    for (const record of jobs.live.values()) {
      this.byId.delete(record.id);
      this.onRetire(record);
    }
    this.tenants.delete(tenant);
    return jobs.live.size + jobs.expired.size;
  }
}
