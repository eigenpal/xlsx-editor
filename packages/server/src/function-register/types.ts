/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The types of the versioned function register (server-workbook-calculation task 4.1; the coverage
// contract of `functions.md`; the columns of `function-register.md`). The register states what
// each worksheet identifier is, how it is planned, and what proof exists. It grants nothing: a
// status comes only from reviewed signatures and evidence records, never from a family label.

/** The planned treatment column of the register. */
export const TREATMENTS = [
  'First set',
  'Local',
  'Snapshot',
  'Context',
  'Report',
  'Inert',
  'Field',
] as const;
export type Treatment = (typeof TREATMENTS)[number];

/** The trigger column beyond ordinary input changes. */
export const RECHECKS = ['Inputs', 'Run', 'Context', 'Version', 'Never'] as const;
export type Recheck = (typeof RECHECKS)[number];

/** The extra binding work column. */
export const REFERENCE_RULES = ['Arguments', 'Inspect', 'Nested', 'Resolve'] as const;
export type ReferenceRule = (typeof REFERENCE_RULES)[number];

/** The first stress case column. `General` needs per-signature bounds before any use. */
export const COSTS = [
  'General',
  'Scan',
  'Pattern',
  'Iterate',
  'Matrix',
  'Nested',
  'Order',
  'Output',
  'Refuse',
] as const;
export type Cost = (typeof COSTS)[number];

/** One row of the register: the identifier exactly as the register spells it. */
export interface InventoryRow {
  readonly name: string;
  readonly family: string;
  /** An ECMA-376 Part 1 subclause `18.17.7.n`, or `extension` for an identifier to investigate. */
  readonly definition: string;
  readonly treatment: Treatment;
  readonly recheck: Recheck;
  readonly references: ReferenceRule;
  readonly cost: Cost;
}

/**
 * The status of an entry (`functions.md`, "Coverage contract"). Only `verified` counts as
 * verified coverage; `partial`, `input-required` and `prohibited` stay outside it.
 */
export const STATUSES = ['planned', 'partial', 'verified', 'input-required', 'prohibited'] as const;
export type Status = (typeof STATUSES)[number];

/**
 * The case kinds that every signature and mode needs, where they apply (`functions.md`, "For every
 * entry, require ordinary, boundary, error, coercion, array or reference and save cases").
 */
export const BASE_CASE_KINDS = [
  'ordinary',
  'boundary',
  'error',
  'coercion',
  'array-or-reference',
  'save',
] as const;

/**
 * A case kind: a base kind; `input-absent` for an entry that needs authorized data or metadata;
 * `preserved` and `no-action` for a prohibited entry; or one optional position, omitted or empty,
 * as `optional:<index>:omitted` and `optional:<index>:empty` (0-based argument index).
 */
export type CaseKind =
  | (typeof BASE_CASE_KINDS)[number]
  | 'input-absent'
  | 'preserved'
  | 'no-action'
  | `optional:${number}:omitted`
  | `optional:${number}:empty`;

/**
 * One reviewed signature of an entry: its written form from the cited subclause, the argument
 * slots, and the modes that need separate evidence. A signature is written by a reviewer after
 * reading the subclause; it is never copied from a handler table.
 */
export interface Signature {
  /** Unique in the entry, such as `default`, `array-form` or `reference-form`. */
  readonly id: string;
  /** The subclause or the committed evidence that defines it. */
  readonly source: string;
  readonly minArgs: number;
  /** Null for a repeating argument list with no fixed end. */
  readonly maxArgs: number | null;
  /** The 0-based positions that a call can omit or leave empty. */
  readonly optional: readonly number[];
  /** The modes that need separate evidence, such as `exact` and `approximate`; at least one. */
  readonly modes: readonly string[];
  /** A null review describes known syntax whose behavior still needs work. */
  readonly review: SignatureReview | null;
}

export interface SignatureReview {
  /** The saved spelling retains any required prefix. */
  readonly spelling: string;
  readonly aliases: readonly string[];
  /** One kind per argument. The last kind repeats for an open list. */
  readonly argumentKinds: readonly string[];
  readonly evaluationOrder: string;
  readonly resultShape: string;
  readonly dependencies: string;
  readonly volatility: Recheck;
  /** Include the charge, unit and bound for the most expensive case. */
  readonly cost: string;
  /** A mode can belong to a different task, for example a spilled result. */
  readonly owners?: readonly (readonly [string, OwnerTask])[];
}

/** A committed test that holds one case. */
export interface TestRef {
  /** Repository-relative path of the test file. */
  readonly file: string;
  /** The exact title of the test in that file. */
  readonly title: string;
  /** The SHA-256 of the test file when the record was reviewed: the input digest. */
  readonly sha256: string;
}

/**
 * One evidence record. `signature` is null while the entry has no reviewed signature: such a record
 * counts toward `partial` only. A record whose result is not `pass` is a gap, never a proof.
 */
export interface EvidenceRecord {
  readonly name: string;
  readonly signature: string | null;
  /** Reviewed signatureKey at the time this case was checked, for a bound case only. */
  readonly signatureKey?: string;
  readonly mode: string | null;
  readonly kind: CaseKind;
  readonly result: 'pass' | 'fail' | 'skip';
  readonly test: TestRef;
}

/** A reviewed reason why a case kind does not apply to one signature and mode. */
export interface Inapplicable {
  readonly name: string;
  readonly signature: string;
  readonly mode: string;
  readonly kind: CaseKind;
  readonly signatureKey?: string;
  readonly reason: string;
}

/** The task that owns the next work on an entry. */
export type OwnerTask = '4.2' | '4.3' | '4.4' | '4.5' | '4.6';

/** The coverage of one signature and mode. */
export interface ModeCoverage {
  readonly owner: OwnerTask;
  readonly reviewed: boolean;
  readonly signature: string;
  readonly mode: string;
  readonly passed: readonly CaseKind[];
  readonly inapplicable: readonly CaseKind[];
  readonly missing: readonly CaseKind[];
  readonly gaps: number;
}

/** One entry of the register with its derived status. */
export interface RegisterEntry extends InventoryRow {
  /** The identifier in upper case: the key of the register. Stored text keeps its spelling. */
  readonly key: string;
  readonly status: Status;
  readonly owner: OwnerTask;
  readonly signatures: readonly Signature[];
  readonly modes: readonly ModeCoverage[];
  /** Passing records of this entry that no reviewed signature holds yet. */
  readonly unbound: readonly EvidenceRecord[];
  /** Counts individual tests, including distinct passing tests of one kind. */
  readonly passes: number;
  /** Records that failed or were skipped: gaps. */
  readonly gaps: readonly EvidenceRecord[];
  /** The first case to add, or the reason no case can make the entry verified yet. */
  readonly next: string | null;
}
