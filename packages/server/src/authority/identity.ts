/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Opaque identities for tenants, principals, documents, sources, snapshots, grants and jobs.
 *
 * The host supplies tenant and principal identities. The authority mints every other identity
 * from the injected random source, so a caller cannot construct a document, source, snapshot,
 * grant or job identity that the authority did not give out. A minted identity is only a lookup
 * key: the authority reads tenant, scope and version from its own records, never from the caller.
 */

declare const brand: unique symbol;
type Opaque<K extends string> = string & { readonly [brand]: K };

export type TenantId = Opaque<'TenantId'>;
export type PrincipalId = Opaque<'PrincipalId'>;
export type DocumentId = Opaque<'DocumentId'>;
export type SourceId = Opaque<'SourceId'>;
export type SnapshotId = Opaque<'SnapshotId'>;
export type GrantToken = Opaque<'GrantToken'>;
export type JobId = Opaque<'JobId'>;
export type JobKey = Opaque<'JobKey'>;

/** The prefix of each minted identity. A token of one kind never parses as another kind. */
export const MINTED_PREFIXES = Object.freeze({
  document: 'doc_',
  source: 'src_',
  snapshot: 'snap_',
  grant: 'grant_',
  job: 'job_',
  decision: 'dec_',
} as const);
export type MintedKind = keyof typeof MINTED_PREFIXES;

const IDENTITY_PATTERN = /^[A-Za-z0-9][A-Za-z0-9._:-]*$/;

/** Keys that would reach an object prototype if some later code used a plain object as a map. */
const RESERVED: readonly string[] = Object.freeze(['__proto__', 'constructor', 'prototype']);

/**
 * Checks one untrusted identity string. It must be a string of 1 to `maxLength` characters,
 * start with a letter or digit, and use only letters, digits, `.`, `_`, `:` and `-`.
 */
export function isIdentityText(value: unknown, maxLength: number): value is string {
  return (
    typeof value === 'string' &&
    value.length > 0 &&
    value.length <= maxLength &&
    IDENTITY_PATTERN.test(value) &&
    !RESERVED.includes(value)
  );
}

export function parseTenantId(value: unknown, maxLength: number): TenantId | null {
  return isIdentityText(value, maxLength) ? (value as TenantId) : null;
}

export function parsePrincipalId(value: unknown, maxLength: number): PrincipalId | null {
  return isIdentityText(value, maxLength) ? (value as PrincipalId) : null;
}

/** A job key comes from the caller for retry detection. It is scoped to the grant's tenant. */
export function parseJobKey(value: unknown, maxLength: number): JobKey | null {
  return isIdentityText(value, maxLength) ? (value as JobKey) : null;
}

/** Checks the form of a minted identity of one kind. Existence is checked by the owner's map. */
export function hasMintedForm(
  kind: MintedKind,
  value: unknown,
  maxLength: number
): value is string {
  return isIdentityText(value, maxLength) && value.startsWith(MINTED_PREFIXES[kind]);
}

/** A SHA-256 digest as 64 lowercase hexadecimal digits. */
const DIGEST_PATTERN = /^[0-9a-f]{64}$/;

export function isDigest(value: unknown): value is string {
  return typeof value === 'string' && DIGEST_PATTERN.test(value);
}

/**
 * Mints identities from the injected random source. One minter belongs to one authority
 * instance. A monotonic prefix prevents a repeated random value from reviving an identity
 * after all records of that grant or source have expired. Keep no list of retired identities.
 */
export class IdentityMinter {
  private ordinal = 0;

  constructor(
    private readonly random: () => string,
    private readonly maxLength: number
  ) {}

  /** Mints one identity of `kind`. `isTaken` asks the owner's map about a live record. */
  mint<T extends string>(kind: Exclude<MintedKind, 'job'>, isTaken: (value: string) => boolean): T {
    if (this.ordinal === Number.MAX_SAFE_INTEGER) throw new RangeError('Identity limit reached.');
    const ordinal = ++this.ordinal;
    const random = this.random();
    if (!isIdentityText(random, this.maxLength)) {
      throw new Error('The authority random source gave a value that is not identity text.');
    }
    const value = `${MINTED_PREFIXES[kind]}${ordinal.toString(36)}_${random}`;
    if (value.length > this.maxLength) throw new RangeError('Identity length limit reached.');
    if (isTaken(value)) {
      throw new Error('The authority random source repeated a live identity.');
    }
    return value as T;
  }

  /** Mints a job identity with its sequence number. */
  mintJob(sequence: number, isTaken: (value: string) => boolean): JobId {
    if (!Number.isSafeInteger(sequence) || sequence < 1) {
      throw new RangeError('A job sequence must be a positive safe integer.');
    }
    const value = `${MINTED_PREFIXES.job}${sequence.toString(36)}_${this.random()}`;
    if (!isIdentityText(value, this.maxLength) || jobSequence(value) !== sequence) {
      throw new Error('The authority random source gave a value that is not identity text.');
    }
    if (isTaken(value)) throw new Error('The authority random source repeated a live identity.');
    return value as JobId;
  }
}

/**
 * A job identity carries the authority's job sequence number in base 36 before its random part:
 * `job_<sequence>_<random>`. The sequence lets the authority tell an expired job from an unknown
 * one in constant space (see `jobs.ts`).
 */
const JOB_SEQUENCE = /^job_([0-9a-z]{1,10})_/;

export function jobSequence(id: string): number | null {
  const match = JOB_SEQUENCE.exec(id);
  if (match === null) return null;
  const value = Number.parseInt(match[1], 36);
  return Number.isSafeInteger(value) ? value : null;
}

/** The default random source: a version 4 UUID from the platform's cryptographic generator. */
export function defaultRandom(): string {
  return globalThis.crypto.randomUUID();
}
