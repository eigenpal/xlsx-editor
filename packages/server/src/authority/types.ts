/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The typed vocabulary of the host authority: operations, stages, job kinds and refusals.
 *
 * Every list here is closed. A grant names exact members of these lists, never a wildcard, and a
 * request that names anything else is refused. The workbook file never supplies any of these
 * values: a connection, query table or external link in the file is inert data
 * (see `declarations.ts`).
 */

/** Operations that a grant can allow on one document (a workbook that the host registered). */
export const DOCUMENT_OPERATIONS = [
  'workbook.read',
  'workbook.edit',
  'workbook.calculate',
  'output.deliver',
] as const;
export type DocumentOperation = (typeof DOCUMENT_OPERATIONS)[number];

/** Operations that a grant can allow on one host-registered source. */
export const SOURCE_OPERATIONS = ['source.read', 'source.refresh'] as const;
export type SourceOperation = (typeof SOURCE_OPERATIONS)[number];

/**
 * The stages where a decision is checked again. Revocation, expiry and a scope change take effect
 * at the next check in any stage. A decision is never reused without a check against the live grant.
 */
export const AUTHORITY_STAGES = [
  'admission',
  'staging',
  'execution',
  'publication',
  'delivery',
] as const;
export type AuthorityStage = (typeof AUTHORITY_STAGES)[number];

/** Kinds of server job. Each kind needs one document operation and one operation per source. */
export const JOB_KINDS = ['calculation', 'refresh', 'output', 'bulk-edit'] as const;
export type JobKind = (typeof JOB_KINDS)[number];

/** The document operation and the per-source operation that each job kind needs. */
export const JOB_KIND_REQUIREMENTS: Readonly<
  Record<JobKind, { readonly document: DocumentOperation; readonly source: SourceOperation }>
> = Object.freeze({
  calculation: Object.freeze({ document: 'workbook.calculate', source: 'source.read' }),
  refresh: Object.freeze({ document: 'workbook.calculate', source: 'source.refresh' }),
  output: Object.freeze({ document: 'output.deliver', source: 'source.read' }),
  'bulk-edit': Object.freeze({ document: 'workbook.edit', source: 'source.read' }),
});

/**
 * Why the authority refused. A refusal never names another tenant's document, source, snapshot or
 * job: an identity that belongs to another tenant and an identity that does not exist give the
 * same code.
 */
export const REFUSAL_CODES = [
  'invalid-identity',
  'invalid-request',
  'invalid-scope',
  'invalid-time',
  'clock-invalid',
  'unknown-grant',
  'revoked',
  'expired',
  'not-yet-valid',
  'tenant-mismatch',
  'document-mismatch',
  'operation-not-granted',
  'source-not-granted',
  'snapshot-unknown',
  'snapshot-superseded',
  'basis-mismatch',
  'decision-unknown',
  'decision-released',
  'job-unknown',
  'job-expired',
  'job-key-reused',
  'job-not-completed',
  'job-finished',
  'limit-exceeded',
] as const;
export type RefusalCode = (typeof REFUSAL_CODES)[number];

/**
 * Codes that require the caller to resynchronize: read the current state again, and never retry
 * the same request. `job-expired` names a job or job key past retention. `snapshot-superseded`
 * names a publication from a version that a newer version replaced.
 */
export const RESYNC_REQUIRED: readonly RefusalCode[] = Object.freeze([
  'job-expired',
  'snapshot-superseded',
]);

export interface AuthorityRefusal {
  readonly code: RefusalCode;
  readonly stage: AuthorityStage;
}

export type AuthorityResult<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: AuthorityRefusal };

export function refuse<T>(code: RefusalCode, stage: AuthorityStage): AuthorityResult<T> {
  return { ok: false, refusal: Object.freeze({ code, stage }) };
}

export function accept<T>(value: T): AuthorityResult<T> {
  return { ok: true, value };
}

export function isMember<T extends string>(list: readonly T[], value: unknown): value is T {
  return typeof value === 'string' && (list as readonly string[]).includes(value);
}
