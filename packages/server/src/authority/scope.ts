/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The exact scope of a grant and the check of one request against it.
 *
 * A scope names one document, its exact document operations, and each source with its exact
 * source operations. There are no wildcards, no "all sources" and no inherited operations. A
 * scope with an unknown operation, a duplicate or too many sources is refused as a whole.
 */

import type { DocumentId, SnapshotId, SourceId } from './identity.ts';
import {
  DOCUMENT_OPERATIONS,
  SOURCE_OPERATIONS,
  isMember,
  type DocumentOperation,
  type RefusalCode,
  type SourceOperation,
} from './types.ts';

export interface SourceGrantInput {
  readonly source: SourceId;
  readonly operations: readonly SourceOperation[];
}

/** What the host asks to grant. The authority copies it into a frozen `GrantScope`. */
export interface GrantScopeInput {
  readonly document: DocumentId;
  readonly operations: readonly DocumentOperation[];
  readonly sources?: readonly SourceGrantInput[];
}

export interface GrantScope {
  readonly document: DocumentId;
  readonly operations: ReadonlySet<DocumentOperation>;
  readonly sources: ReadonlyMap<SourceId, ReadonlySet<SourceOperation>>;
}

/** One source that a request reads, and optionally the exact snapshot version to read. */
export interface SourceAccess {
  readonly source: SourceId;
  readonly operation: SourceOperation;
  readonly snapshot?: SnapshotId;
}

/** What a caller asks to do. Each field is checked against the grant's own record. */
export interface AccessRequest {
  readonly document: DocumentId;
  readonly operation: DocumentOperation;
  readonly sources?: readonly SourceAccess[];
}

function exactSet<T extends string>(
  list: readonly T[],
  value: unknown,
  allowEmpty: boolean
): Set<T> | null {
  if (!Array.isArray(value) || value.length > list.length || (!allowEmpty && value.length === 0)) {
    return null;
  }
  const out = new Set<T>();
  for (const item of value as unknown[]) {
    if (!isMember(list, item) || out.has(item)) return null;
    out.add(item);
  }
  return out;
}

/**
 * Copies a host scope into a frozen record. Gives `null` when the scope is not exact. The caller
 * checks that the document and each source belong to the grant's tenant.
 */
export function normalizeScope(input: unknown, maxSources: number): GrantScope | null {
  if (typeof input !== 'object' || input === null) return null;
  const raw = input as Partial<GrantScopeInput>;
  if (typeof raw.document !== 'string') return null;
  const operations = exactSet(DOCUMENT_OPERATIONS, raw.operations, false);
  if (operations === null) return null;
  const sources = new Map<SourceId, ReadonlySet<SourceOperation>>();
  const rawSources: unknown = raw.sources ?? [];
  if (!Array.isArray(rawSources) || rawSources.length > maxSources) return null;
  for (const entry of rawSources as unknown[]) {
    if (typeof entry !== 'object' || entry === null) return null;
    const { source, operations: sourceOps } = entry as Partial<SourceGrantInput>;
    if (typeof source !== 'string' || sources.has(source)) return null;
    const ops = exactSet(SOURCE_OPERATIONS, sourceOps, false);
    if (ops === null) return null;
    sources.set(source, ops);
  }
  return Object.freeze({ document: raw.document, operations, sources });
}

/**
 * Copies a request into a frozen record, or gives `null` when its form is wrong. The copy is what
 * the authority keeps, so a caller that changes its own object later changes nothing.
 */
export function normalizeRequest(input: unknown, maxSources: number): AccessRequest | null {
  if (typeof input !== 'object' || input === null) return null;
  const raw = input as Partial<AccessRequest>;
  if (typeof raw.document !== 'string' || !isMember(DOCUMENT_OPERATIONS, raw.operation)) {
    return null;
  }
  const rawSources: unknown = raw.sources ?? [];
  if (!Array.isArray(rawSources) || rawSources.length > maxSources) return null;
  const sources: SourceAccess[] = [];
  const seen = new Set<string>();
  for (const entry of rawSources as unknown[]) {
    if (typeof entry !== 'object' || entry === null) return null;
    const { source, operation, snapshot } = entry as Partial<SourceAccess>;
    if (typeof source !== 'string' || seen.has(source)) return null;
    if (!isMember(SOURCE_OPERATIONS, operation)) return null;
    if (snapshot !== undefined && typeof snapshot !== 'string') return null;
    seen.add(source);
    sources.push(
      Object.freeze(
        snapshot === undefined ? { source, operation } : { source, operation, snapshot }
      )
    );
  }
  return Object.freeze({
    document: raw.document,
    operation: raw.operation,
    sources: Object.freeze(sources),
  });
}

/** Gives the first reason that the scope does not cover the request, or `null`. */
export function uncoveredReason(scope: GrantScope, request: AccessRequest): RefusalCode | null {
  if (scope.document !== request.document) return 'document-mismatch';
  if (!scope.operations.has(request.operation)) return 'operation-not-granted';
  for (const access of request.sources ?? []) {
    const allowed = scope.sources.get(access.source);
    if (allowed === undefined || !allowed.has(access.operation)) return 'source-not-granted';
  }
  return null;
}
