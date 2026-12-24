/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The reply of a calculation command on the wire, from a workbook writer worker to the supervisor
 * (server tasks 3.7 and 8.3; design section 2, step 4, and section 4). Internal to the server. A
 * pure codec: no I/O, no clock, no state, nothing that reads a workbook or evaluates a formula.
 * ECMA-376 is silent on transport and result publication: design section 1 makes them project
 * decisions.
 *
 * One fixed size (`CALCULATION_REPLY_BYTES`) for a success and a failure, so the reply bound of the
 * command is a constant and a reader never allocates from a declared length. A reply carries only
 * fixed codes and aggregate counts: no address, no sheet name, no formula, no value and no
 * workbook text. An ordinary cell error value (a calculated result) and an unsupported result (a
 * diagnostic, nothing to publish) have separate counts, so neither can stand in for the other.
 *
 * Layout, big endian:
 *
 * | Offset | Size | Field |
 * | --- | --- | --- |
 * | 0 | 4 | magic "XCLR" |
 * | 4 | 1 | version, 1 |
 * | 5 | 1 | tag: 1 success, 2 failure |
 * | 6 | 1 | success: run kind, failure: failure code (1-based list position) |
 * | 7 | 1 | success: diagnostic (0 none, else 1-based list position), failure: 0 |
 * | 8 | 8 | revision (U53) |
 * | 16 | 8 | result sequence (U53) |
 * | 24 | 8 | writer token (U53) |
 * | 32 | 16 | success: result generation, failure: 0 |
 * | 48 | 32 | SHA-256 of the request content, as the worker computed it |
 * | 80 | 48 | success: twelve u32 counts in `COUNT_FIELDS` order, failure: 0 |
 *
 * Canonical and fail closed, as `calculate.ts`: one encoding for each value; the decoder checks
 * the magic, the version, the exact length, each code against its fixed list, each number
 * against its range, the relations between the counts and every unused byte as zero, and refuses
 * with `null`. The encoder refuses with `null` any value that the decoder would refuse, so a
 * worker can never send a count past its bound: it must send the failure `work-limit` instead.
 * Each code list is the wire table of its union: append only. A decoded value is frozen.
 */
import { GRAPH_LIMITS, type GraphFailure } from '../workbook-calculation/budget';
import type { CalculationRefusalCode } from '../workbook-calculation/request/types';

const MAGIC = 0x5843_4c52; // "XCLR"
const VERSION = 1;
const TAG_SUCCESS = 1;
const TAG_FAILURE = 2;
const GENERATION_AT = 32;
const GENERATION_BYTES = 16;
const DIGEST_AT = 48;
const DIGEST_BYTES = 32;
const COUNTS_AT = 80;
const U53_HIGH_MAX = 0x1f_ffff;

/** The size of every calculation reply, success or failure. */
export const CALCULATION_REPLY_BYTES = 128;

/**
 * The most formula cells that one count can name: the formulas of the whole job budget. A job
 * that holds more formulas stops with `work-limit` before it can reply.
 */
export const CALCULATION_REPLY_MAX_CELLS = GRAPH_LIMITS.formulas;
/** The most work that one count can name: the reference visits of the whole job budget. */
export const CALCULATION_REPLY_MAX_WORK = GRAPH_LIMITS.visits;

/** Which run the worker did. `dirty` covers each workbook, sheet, cell and area scope. */
export const CALCULATION_RUN_KINDS = ['dirty', 'full', 'rebuild'] as const;
export type CalculationRunKind = (typeof CALCULATION_RUN_KINDS)[number];

/**
 * Why a formula in the scope of a successful run has no current value: a cycle, then a work
 * limit, then text conversion, then the first other reason. Append new codes at the end.
 * The wire carries the position.
 * An incomplete sheet may hold formulas outside the cell index. Report this
 * separately when all the indexed formulas have results.
 *
 * - `circular-reference`: a cycle, and the run did not iterate it.
 * - `iteration-unverified`: the workbook asks for iteration without committed evidence.
 * - `unsupported-formula`: the engine gave an unsupported result.
 * - `input-not-calculated`: a precedent is stale, unsupported or excluded.
 * - `excluded-by-mode`: the calculation mode or the scope left a reader stale.
 * - `incomplete-snapshot`: indexed cells are current but the worksheet coverage is incomplete.
 * - `work-limit`: at least one formula needs more work than the run can give it. The other
 *   formulas have their results. The failure of the same name publishes nothing.
 * - `text-conversion`: a formula cannot convert a value to or from text.
 */
export const CALCULATION_DIAGNOSTICS = [
  'circular-reference',
  'iteration-unverified',
  'unsupported-formula',
  'input-not-calculated',
  'excluded-by-mode',
  'incomplete-snapshot',
  'work-limit',
  'text-conversion',
] as const;
export type CalculationDiagnostic = (typeof CALCULATION_DIAGNOSTICS)[number];

/**
 * Why a calculation published nothing. The request refusals come first, in their own order; then
 * the session checks, the calculation settings, the stops of a run (each graph resource is
 * `work-limit`) and `unavailable`: the worker has no calculation engine for the session. A
 * `malformed` failure trusts nothing of the command: its writer token and its digest are zero.
 */
export const CALCULATION_FAILURES = [
  'malformed',
  'too-many-areas',
  'unknown-sheet',
  'mode-changed',
  'mode-unknown',
  'manual-mode',
  'automatic-not-approved',
  'scope-not-allowed',
  'revision-mismatch',
  'generation-mismatch',
  'writer-token-mismatch',
  'settings-conflict',
  'precision-unverified',
  'cancelled',
  'work-limit',
  'unstable-reads',
  'invalid-source',
  'unavailable',
] as const;
export type CalculationFailureCode = (typeof CALCULATION_FAILURES)[number];

/** Exactly the members of `T`: a missing member fails the typecheck where it is used. */
type Covers<T, L extends readonly unknown[]> = [Exclude<T, L[number]>] extends [never]
  ? true
  : never;
// Every request refusal and every graph stop has a failure code.
const refusalsCovered: Covers<CalculationRefusalCode, typeof CALCULATION_FAILURES> = true;
void refusalsCovered;

/** Aggregate counts of one run. Nothing names a cell. */
export interface CalculationCounts {
  /** Formulas with a current calculated value, cell error values included. */
  readonly current: number;
  /** Of `current`: the formulas whose value is an ordinary cell error value. */
  readonly errors: number;
  /** Formulas with an unsupported result. Never in `current` or `errors`. */
  readonly unsupported: number;
  /** Formulas in scope with no current result: stale, blocked or excluded. */
  readonly missing: number;
  /** Formulas in a cycle. */
  readonly participants: number;
  readonly evaluations: number;
  readonly passes: number;
  readonly steps: number;
  readonly visits: number;
  /** Formulas whose earlier result the run invalidated. */
  readonly invalidated: number;
  /** Formulas whose earlier proof the run reused without an evaluation. */
  readonly reused: number;
  /** Results that the run held back from publication. */
  readonly held: number;
}

/** The counts in their wire order. Append only. */
export const COUNT_FIELDS = [
  'current',
  'errors',
  'unsupported',
  'missing',
  'participants',
  'evaluations',
  'passes',
  'steps',
  'visits',
  'invalidated',
  'reused',
  'held',
] as const satisfies readonly (keyof CalculationCounts)[];
const countsCovered: Covers<keyof CalculationCounts, typeof COUNT_FIELDS> = true;
void countsCovered;

const CELL_COUNTS: ReadonlySet<keyof CalculationCounts> = new Set([
  'current',
  'errors',
  'unsupported',
  'missing',
  'participants',
  'invalidated',
  'reused',
  'held',
]);

export interface CalculationReplySuccess {
  readonly ok: true;
  /** The exact edit revision of the calculated values, at least 1. */
  readonly revision: number;
  /** The sequence of the published result, at least 1. */
  readonly resultSequence: number;
  /** The result generation key: 32 lowercase hex digits. */
  readonly generation: string;
  /** The writer lease token of the command, positive. */
  readonly writerToken: number;
  /** The SHA-256 of the request content, as the worker computed it: 64 lowercase hex digits. */
  readonly contentDigest: string;
  readonly run: CalculationRunKind;
  readonly counts: CalculationCounts;
  readonly diagnostic: CalculationDiagnostic | null;
}

export interface CalculationReplyFailure {
  readonly ok: false;
  readonly code: CalculationFailureCode;
  /** The session revision when the worker refused, at least 1. */
  readonly revision: number;
  /** The sequence of the last published result, 0 when there is none. */
  readonly resultSequence: number;
  /** The writer lease token of the command: positive, or 0 for `malformed` only. */
  readonly writerToken: number;
  /** As for a success: 64 lowercase hex digits, all zero for `malformed` only. */
  readonly contentDigest: string;
}

export type CalculationReply = CalculationReplySuccess | CalculationReplyFailure;

/** The failure code of a request refusal. */
export function calculationFailureOfRefusal(code: CalculationRefusalCode): CalculationFailureCode {
  return code;
}

/** The failure code of a graph stop. Each exhausted resource is `work-limit`. */
export function calculationFailureOfStop(reason: GraphFailure): CalculationFailureCode {
  switch (reason) {
    case 'cancelled':
    case 'unstable-reads':
    case 'invalid-source':
    case 'precision-unverified':
      return reason;
    default:
      return 'work-limit';
  }
}

// ---- Helpers ------------------------------------------------------------------------------------

function isInt(n: unknown, min: number, max: number): n is number {
  return typeof n === 'number' && Number.isSafeInteger(n) && n >= min && n <= max;
}

function writeU53(view: DataView, at: number, n: number): void {
  view.setUint32(at, Math.floor(n / 2 ** 32));
  view.setUint32(at + 4, n >>> 0);
}

function readU53(view: DataView, at: number): number {
  const high = view.getUint32(at);
  return high > U53_HIGH_MAX ? -1 : high * 2 ** 32 + view.getUint32(at + 4);
}

const HEX = '0123456789abcdef';

function hexBytes(text: unknown, n: number): Uint8Array | null {
  if (typeof text !== 'string' || text.length !== 2 * n) return null;
  const out = new Uint8Array(n);
  for (let i = 0; i < n; i += 1) {
    const hi = HEX.indexOf(text[2 * i]!);
    const lo = HEX.indexOf(text[2 * i + 1]!);
    if (hi < 0 || lo < 0) return null;
    out[i] = hi * 16 + lo;
  }
  return out;
}

function hexText(bytes: Uint8Array, at: number, n: number): string {
  let out = '';
  for (let i = at; i < at + n; i += 1) out += HEX[bytes[i]! >> 4]! + HEX[bytes[i]! & 15]!;
  return out;
}

function isZero(bytes: Uint8Array): boolean {
  for (const b of bytes) if (b !== 0) return false;
  return true;
}

function own(value: unknown, key: string): unknown {
  return Object.prototype.hasOwnProperty.call(value, key)
    ? (value as Record<string, unknown>)[key]
    : undefined;
}

/** The counts, or null when one is out of range or two disagree. */
function checkCounts(value: unknown): CalculationCounts | null {
  if (value === null || typeof value !== 'object') return null;
  const out = Object.create(null) as Record<keyof CalculationCounts, number>;
  for (const field of COUNT_FIELDS) {
    const n = own(value, field);
    const max = CELL_COUNTS.has(field) ? CALCULATION_REPLY_MAX_CELLS : CALCULATION_REPLY_MAX_WORK;
    if (!isInt(n, 0, max)) return null;
    out[field] = n;
  }
  if (out.errors > out.current) return null;
  if (out.current + out.unsupported + out.missing > CALCULATION_REPLY_MAX_CELLS) return null;
  return Object.freeze({ ...out });
}

/** True when the diagnostic fits the counts. */
function diagnosticFits(diagnostic: CalculationDiagnostic | null, c: CalculationCounts): boolean {
  if (diagnostic === 'incomplete-snapshot')
    return c.unsupported === 0 && c.missing === 0 && c.participants === 0;
  if (diagnostic === 'work-limit' || diagnostic === 'text-conversion') return c.unsupported > 0;
  if ((diagnostic === null) !== (c.unsupported === 0 && c.missing === 0)) return false;
  // A cycle diagnostic needs a cycle.
  if (diagnostic === 'circular-reference' || diagnostic === 'iteration-unverified') {
    return c.participants > 0;
  }
  return true;
}

// ---- Codec --------------------------------------------------------------------------------------

/** The canonical bytes of a reply, or null when the decoder would refuse it. */
export function encodeCalculationReply(value: unknown): Uint8Array | null {
  if (value === null || typeof value !== 'object') return null;
  const ok = own(value, 'ok');
  const revision = own(value, 'revision');
  const resultSequence = own(value, 'resultSequence');
  const writerToken = own(value, 'writerToken');
  const digest = hexBytes(own(value, 'contentDigest'), DIGEST_BYTES);
  if (digest === null || !isInt(revision, 1, Number.MAX_SAFE_INTEGER)) return null;
  const out = new Uint8Array(CALCULATION_REPLY_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC);
  view.setUint8(4, VERSION);
  writeU53(view, 8, revision);
  out.set(digest, DIGEST_AT);
  if (ok === true) {
    const run = CALCULATION_RUN_KINDS.indexOf(own(value, 'run') as CalculationRunKind);
    const raw = own(value, 'diagnostic');
    const diagnostic = raw === null ? null : (raw as CalculationDiagnostic);
    const diagnosticAt = diagnostic === null ? -1 : CALCULATION_DIAGNOSTICS.indexOf(diagnostic);
    const generation = hexBytes(own(value, 'generation'), GENERATION_BYTES);
    const counts = checkCounts(own(value, 'counts'));
    if (
      run < 0 ||
      (diagnostic !== null && diagnosticAt < 0) ||
      generation === null ||
      counts === null ||
      !diagnosticFits(diagnostic, counts) ||
      !isInt(resultSequence, 1, Number.MAX_SAFE_INTEGER) ||
      !isInt(writerToken, 1, Number.MAX_SAFE_INTEGER) ||
      isZero(digest)
    ) {
      return null;
    }
    view.setUint8(5, TAG_SUCCESS);
    view.setUint8(6, run + 1);
    view.setUint8(7, diagnosticAt + 1);
    writeU53(view, 16, resultSequence);
    writeU53(view, 24, writerToken);
    out.set(generation, GENERATION_AT);
    COUNT_FIELDS.forEach((field, i) => view.setUint32(COUNTS_AT + 4 * i, counts[field]));
    return out;
  }
  if (ok !== false) return null;
  const code = CALCULATION_FAILURES.indexOf(own(value, 'code') as CalculationFailureCode);
  const malformed = code === 0;
  if (
    code < 0 ||
    !isInt(resultSequence, 0, Number.MAX_SAFE_INTEGER) ||
    !isInt(writerToken, malformed ? 0 : 1, malformed ? 0 : Number.MAX_SAFE_INTEGER) ||
    isZero(digest) !== malformed
  ) {
    return null;
  }
  view.setUint8(5, TAG_FAILURE);
  view.setUint8(6, code + 1);
  writeU53(view, 16, resultSequence);
  writeU53(view, 24, writerToken);
  return out;
}

/** The reply of canonical bytes, or null. */
export function decodeCalculationReply(bytes: unknown): CalculationReply | null {
  if (!(bytes instanceof Uint8Array) || bytes.length !== CALCULATION_REPLY_BYTES) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== MAGIC || view.getUint8(4) !== VERSION) return null;
  const tag = view.getUint8(5);
  const revision = readU53(view, 8);
  const resultSequence = readU53(view, 16);
  const writerToken = readU53(view, 24);
  const contentDigest = hexText(bytes, DIGEST_AT, DIGEST_BYTES);
  if (revision < 1 || resultSequence < 0 || writerToken < 0) return null;
  if (tag === TAG_SUCCESS) {
    const run = CALCULATION_RUN_KINDS[view.getUint8(6) - 1];
    const diagnosticByte = view.getUint8(7);
    const diagnostic =
      diagnosticByte === 0 ? null : (CALCULATION_DIAGNOSTICS[diagnosticByte - 1] ?? undefined);
    const raw = Object.create(null) as Record<string, number>;
    COUNT_FIELDS.forEach((field, i) => {
      raw[field] = view.getUint32(COUNTS_AT + 4 * i);
    });
    const counts = checkCounts(raw);
    if (
      run === undefined ||
      diagnostic === undefined ||
      counts === null ||
      !diagnosticFits(diagnostic, counts) ||
      resultSequence < 1 ||
      writerToken < 1 ||
      isZero(bytes.subarray(DIGEST_AT, DIGEST_AT + DIGEST_BYTES))
    ) {
      return null;
    }
    return Object.freeze({
      ok: true,
      revision,
      resultSequence,
      generation: hexText(bytes, GENERATION_AT, GENERATION_BYTES),
      writerToken,
      contentDigest,
      run,
      counts,
      diagnostic,
    });
  }
  if (tag !== TAG_FAILURE) return null;
  const code = CALCULATION_FAILURES[view.getUint8(6) - 1];
  if (code === undefined || view.getUint8(7) !== 0) return null;
  if (!isZero(bytes.subarray(GENERATION_AT, DIGEST_AT)) || !isZero(bytes.subarray(COUNTS_AT))) {
    return null;
  }
  const malformed = code === 'malformed';
  const zeroDigest = isZero(bytes.subarray(DIGEST_AT, DIGEST_AT + DIGEST_BYTES));
  if (zeroDigest !== malformed || (writerToken === 0) !== malformed) return null;
  return Object.freeze({
    ok: false,
    code,
    revision,
    resultSequence,
    writerToken,
    contentDigest,
  });
}
