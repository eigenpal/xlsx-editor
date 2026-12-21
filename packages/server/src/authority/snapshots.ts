/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Versioned, immutable snapshot descriptors of host-registered sources.
 *
 * A snapshot descriptor holds identity and shape only: an opaque snapshot ID, the source, a
 * version that increases by one for each publication, column identities, types and units, a row
 * count and a digest. It never holds a credential, a source location or row data. The host keeps
 * those outside the authority, the workbook, job messages and diagnostics.
 *
 * Each live decision that reads a version pins it. A pinned version is never retired. An unpinned
 * superseded version stays readable inside the recovery window and is then retired by `sweep`.
 */

import {
  isDigest,
  isIdentityText,
  type SnapshotId,
  type SourceId,
  type TenantId,
} from './identity.ts';
import type { AuthorityLimits, RetentionPolicy } from './limits.ts';
import { accept, isMember, refuse, type AuthorityResult } from './types.ts';

export const COLUMN_TYPES = ['number', 'text', 'boolean', 'date', 'error'] as const;
export type ColumnType = (typeof COLUMN_TYPES)[number];

export interface SnapshotColumn {
  readonly id: string;
  readonly type: ColumnType;
  readonly unit?: string;
}

/** What the host publishes for one new version. */
export interface SnapshotInput {
  readonly columns: readonly SnapshotColumn[];
  readonly rowCount: number;
  readonly digest: string;
}

/** The frozen descriptor of one published version. */
export interface SnapshotInfo {
  readonly snapshot: SnapshotId;
  readonly source: SourceId;
  readonly version: number;
  readonly columns: readonly SnapshotColumn[];
  readonly rowCount: number;
  readonly digest: string;
  readonly publishedAt: number;
}

export interface SnapshotRecord {
  readonly info: SnapshotInfo;
  readonly tenant: TenantId;
  supersededAt: number | null;
  pins: number;
}

interface SourceRecord {
  readonly tenant: TenantId;
  /** Retained versions, oldest first. */
  readonly versions: SnapshotRecord[];
  nextVersion: number;
}

const UNIT_PATTERN = /^[\p{L}\p{N} %./_-]{1,32}$/u;

function normalizeColumns(value: unknown, limits: AuthorityLimits): SnapshotColumn[] | null {
  if (!Array.isArray(value) || value.length === 0 || value.length > limits.maxColumnsPerSnapshot) {
    return null;
  }
  const seen = new Set<string>();
  const columns: SnapshotColumn[] = [];
  for (const entry of value as unknown[]) {
    if (typeof entry !== 'object' || entry === null) return null;
    const { id, type, unit } = entry as Partial<SnapshotColumn>;
    if (!isIdentityText(id, limits.maxIdentityLength) || seen.has(id)) return null;
    if (!isMember(COLUMN_TYPES, type)) return null;
    if (unit !== undefined && (typeof unit !== 'string' || !UNIT_PATTERN.test(unit))) return null;
    seen.add(id);
    columns.push(Object.freeze(unit === undefined ? { id, type } : { id, type, unit }));
  }
  return columns;
}

/** The snapshot records of one authority instance. Never shared between instances. */
export class SnapshotRegistry {
  private readonly sources = new Map<SourceId, SourceRecord>();
  private readonly byId = new Map<SnapshotId, SnapshotRecord>();
  private pinCount = 0;

  constructor(private readonly limits: AuthorityLimits) {}

  hasSnapshot(id: string): boolean {
    return this.byId.has(id as SnapshotId);
  }

  hasSource(id: string): boolean {
    return this.sources.has(id as SourceId);
  }

  registerSource(tenant: TenantId, source: SourceId): void {
    this.sources.set(source, { tenant, versions: [], nextVersion: 1 });
  }

  /** The tenant that owns a source, or `null` for an unknown source. */
  sourceTenant(source: string): TenantId | null {
    return this.sources.get(source as SourceId)?.tenant ?? null;
  }

  publish(
    tenant: TenantId,
    source: SourceId,
    input: unknown,
    now: number,
    snapshot: SnapshotId
  ): AuthorityResult<SnapshotInfo> {
    const record = this.sources.get(source);
    if (record === undefined || record.tenant !== tenant)
      return refuse('source-not-granted', 'staging');
    if (typeof input !== 'object' || input === null) return refuse('invalid-request', 'staging');
    const raw = input as Partial<SnapshotInput>;
    const columns = normalizeColumns(raw.columns, this.limits);
    const rowCount = raw.rowCount;
    if (
      columns === null ||
      typeof rowCount !== 'number' ||
      !Number.isSafeInteger(rowCount) ||
      rowCount < 0 ||
      rowCount > this.limits.maxRowsPerSnapshot ||
      !isDigest(raw.digest)
    ) {
      return refuse('invalid-request', 'staging');
    }
    if (record.versions.length >= this.limits.maxVersionsPerSource) {
      return refuse('limit-exceeded', 'staging');
    }
    const info: SnapshotInfo = Object.freeze({
      snapshot,
      source,
      version: record.nextVersion,
      columns: Object.freeze(columns),
      rowCount,
      digest: raw.digest,
      publishedAt: now,
    });
    const previous = record.versions.at(-1);
    if (previous !== undefined) previous.supersededAt = now;
    const entry: SnapshotRecord = { info, tenant, supersededAt: null, pins: 0 };
    record.versions.push(entry);
    record.nextVersion += 1;
    this.byId.set(snapshot, entry);
    return accept(info);
  }

  /**
   * Finds the version a request reads: the named snapshot, or the latest version of the source.
   * A snapshot of another tenant or another source gives `null`, the same as an unknown one.
   */
  resolve(tenant: TenantId, source: SourceId, snapshot: string | undefined): SnapshotRecord | null {
    const record = this.sources.get(source);
    if (record === undefined || record.tenant !== tenant) return null;
    if (snapshot === undefined) return record.versions.at(-1) ?? null;
    const entry = this.byId.get(snapshot as SnapshotId);
    if (entry === undefined || entry.tenant !== tenant || entry.info.source !== source) return null;
    return entry;
  }

  /** True while the registry still holds this exact version. */
  isRetained(entry: SnapshotRecord): boolean {
    return this.byId.get(entry.info.snapshot) === entry;
  }

  /**
   * Removes a source and every version of it. The caller first releases every decision that
   * pins one of its versions; a pinned version here is an authority fault, and this throws.
   * Gives the number of versions removed.
   */
  disposeSource(source: SourceId): number {
    const record = this.sources.get(source);
    if (record === undefined) return 0;
    if (record.versions.some((entry) => entry.pins > 0)) {
      throw new Error('A disposed source still has a pinned version.');
    }
    for (const entry of record.versions) this.byId.delete(entry.info.snapshot);
    this.sources.delete(source);
    return record.versions.length;
  }

  /** The latest version of a source, for staleness reports. */
  latestVersion(source: SourceId): number {
    return this.sources.get(source)?.versions.at(-1)?.info.version ?? 0;
  }

  pin(entry: SnapshotRecord): void {
    entry.pins += 1;
    this.pinCount += 1;
  }

  unpin(entry: SnapshotRecord): void {
    if (entry.pins <= 0) throw new Error('A snapshot reference was released twice.');
    entry.pins -= 1;
    this.pinCount -= 1;
  }

  /** References that live decisions hold now. */
  activePins(): number {
    return this.pinCount;
  }

  /** Retires unpinned superseded versions outside the retention policy. Gives the count. */
  sweep(now: number, retention: RetentionPolicy): number {
    let retired = 0;
    for (const record of this.sources.values()) {
      const keep: SnapshotRecord[] = [];
      const latest = record.versions.length - 1;
      for (let i = latest; i >= 0; i -= 1) {
        const entry = record.versions[i];
        const age = latest - i;
        const expired =
          entry.supersededAt !== null &&
          (age > retention.retainSupersededVersions ||
            now - entry.supersededAt >= retention.snapshotRecoveryWindowMs);
        if (i === latest || entry.pins > 0 || !expired) {
          keep.unshift(entry);
        } else {
          this.byId.delete(entry.info.snapshot);
          retired += 1;
        }
      }
      record.versions.length = 0;
      for (const entry of keep) record.versions.push(entry);
    }
    return retired;
  }
}
