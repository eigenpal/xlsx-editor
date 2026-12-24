/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The fixed code lists of the write and confirm envelopes (`write.ts`). Each list is the wire
 * table of one union type: a code travels as its position in the list, never as text, and a
 * position outside the list is refused. The type checks below fail when a union gains a member
 * that its list lacks, so a new code can never pass unencoded. The order is the wire format:
 * append only.
 */
import type { CommandField, CommandKind, CommandRefusalCode } from '../workbook-command';
import type { HistoryEffect, WriterStoreCode } from '../workbook-writer/types';

/** Exactly the members of `T`: a missing member fails the typecheck where it is used. */
type Covers<T, L extends readonly T[]> = [Exclude<T, L[number]>] extends [never] ? true : never;

export const COMMAND_KINDS = ['edit', 'undo', 'redo'] as const satisfies readonly CommandKind[];
const kindsCovered: Covers<CommandKind, typeof COMMAND_KINDS> = true;

export const OUTCOMES = ['accepted', 'no-op'] as const;
export type WriteOutcome = (typeof OUTCOMES)[number];

export const HISTORY_EFFECTS = [
  'unchanged',
  'added',
  'moved',
  'cleared',
] as const satisfies readonly HistoryEffect[];
const historyCovered: Covers<HistoryEffect, typeof HISTORY_EFFECTS> = true;

export const COMMAND_FIELDS = [
  'body',
  'protocol',
  'generation',
  'requestId',
  'baseRevision',
  'kind',
  'ops',
  'op',
  'sheet',
  'ref',
  'value',
  'selection',
] as const satisfies readonly CommandField[];
const fieldsCovered: Covers<CommandField, typeof COMMAND_FIELDS> = true;

const COMMAND_REFUSALS = [
  'malformed',
  'too-large',
  'unsupported-operation',
  'internal-operation',
  'mixed-sheets',
  'too-many-ranges',
  'digest-failed',
  'stale-generation',
  'request-gap',
  'request-reused',
  'request-expired',
  'stale-revision',
  'busy',
  'closed',
] as const satisfies readonly CommandRefusalCode[];
const commandRefusalsCovered: Covers<CommandRefusalCode, typeof COMMAND_REFUSALS> = true;

/**
 * The refusal codes of the worker command processor: the command boundary's own codes, then the
 * writer's (`store-refused` with its `storeCode`, `too-many-ops`), and the two codes after which
 * the processor is closed (`disposed`, `diverged`).
 */
export const PROCESSOR_REFUSALS = [
  ...COMMAND_REFUSALS,
  'store-refused',
  'too-many-ops',
  'disposed',
  'diverged',
  'revision-limit',
] as const;
export type ProcessorRefusalCode = (typeof PROCESSOR_REFUSALS)[number];

/** The store's fixed refusal codes (`OpRejection['code']`) and the writer's `history-limit`. */
export const STORE_CODES = [
  'unknown-sheet',
  'bad-reference',
  'bad-value',
  'text-too-long',
  'bad-size',
  'merge-one-cell',
  'merge-overlap',
  'merge-drops-values',
  'bad-position',
  'invalid-sheet',
  'shared-formula',
  'unreadable-formula',
  'formula-syntax',
  'unsupported-function',
  'unknown-formula-reference',
  'invalid-character',
  'unsupported-package',
  'cell-alternate-content',
  'bad-format',
  'unreadable-number-format',
  'range-too-large',
  'too-many-rows',
  'resize-anchor',
  'clear-too-large',
  'style-limit',
  'invalid-part',
  'locked',
  'nothing-to-undo',
  'nothing-to-redo',
  'structure-blocked',
  'sheet-range-blocked',
  'sheet-name-too-long',
  'grid-full',
  'stale-revision',
  'history-limit',
  'sheet-name-invalid',
  'sheet-name-taken',
  'sheet-name-ambiguous',
  'last-sheet',
  'r1c1-formula',
  'table-name-invalid',
  'table-name-taken',
  'table-headers-invalid',
  'table-header',
  'table-overlap',
  'table-range-invalid',
  'table-unknown',
  'table-unverified',
  'table-reference',
  'table-destructive',
  'unsupported-op',
  'filter-header',
  'filter-last-record',
  'filter-hidden-record',
  'filter-row-count',
  'filter-protected',
  'filter-range-start',
  'filter-range-end',
  'filter-record-chain',
  'filter-record-used',
] as const satisfies readonly WriterStoreCode[];
const storeCovered: Covers<WriterStoreCode, typeof STORE_CODES> = true;

/** Why a worker refused a confirm. After any of them the parent disposes the worker. */
export const CONFIRM_REFUSALS = [
  /** No prepared command is held. */
  'not-pending',
  /** The request id is not the one of the held command. */
  'request-mismatch',
  /** The journal sequence is not above the last confirmed or replayed one. */
  'sequence',
  /** The committed revision of the context is not the held receipt's revision. */
  'revision',
  /** The processor refused the confirm and closed. */
  'disposed',
] as const;
export type ConfirmRefusalCode = (typeof CONFIRM_REFUSALS)[number];

void [kindsCovered, historyCovered, fieldsCovered, commandRefusalsCovered, storeCovered];

/** The wire byte of a code: 1 + its position, or 0 for `null`. */
export function codeByte<T extends string>(list: readonly T[], value: T | null): number {
  if (value === null) return 0;
  const i = list.indexOf(value);
  return i < 0 ? -1 : i + 1;
}

/** The code of a wire byte: `null` for 0, `undefined` for a byte outside the list. */
export function byteCode<T extends string>(list: readonly T[], byte: number): T | null | undefined {
  if (byte === 0) return null;
  return byte <= list.length ? list[byte - 1] : undefined;
}
