/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The calculation request on the wire between the supervisor and a workbook writer worker, and its
 * identity (server task 3.4; design section 2, step 4, and section 4). Internal to the server. Pure
 * codecs: no I/O, no clock, no state, nothing that reads a workbook or evaluates a formula.
 *
 * - **Request content** (`CALCULATION_CONTENT_FIXED_BYTES` and 16 bytes for each target area): the
 *   canonical bytes of one validated request (`workbook-calculation/request`): the job, the mode,
 *   the scope, its targets and the pinned revision. Nothing of the session is in it, so a retry of
 *   the same request has the same bytes.
 * - **Calculation command** (`CALCULATION_COMMAND_FIXED_BYTES` and the content): the job channel
 *   body. It adds the writer lease token and the 16-byte open generation of the session, which
 *   the worker compares with its own before it plans the run.
 * - **Identity** (`calculationIdentity`): the SHA-256 of the content (the request identity, which
 *   names one content for one request id), and the coalescing key: the SHA-256 of the content
 *   with the revision bytes set to zero. Two requests have one key only when the job, the mode,
 *   the scope kind, the sheet, the flag and every target area are equal, so a run that serves
 *   both calculates exactly what each asked for. The revision is left out: admission moves a
 *   pending run to the newest revision and refuses an older one (design section 2, step 4:
 *   "Coalesce rapid edits by taking the union of pending changes since the last published
 *   result").
 *
 * Canonical and fail closed, as `save.ts`: big endian; one encoding for each value; each decoder
 * checks the magic, the version, every reserved byte, each code against its fixed list, each
 * number against its range, the unused fields as zero, the target order (strictly ascending, so
 * no duplicate), the single-cell rule and the exact length, and refuses with `null`. An encoder
 * takes any request that `validateCalculationRequest` accepts and writes its canonical form, so
 * a decoded value always encodes to the same bytes. Numbers that can pass 2^32 travel as U53: a
 * high u32 at most 0x1fffff, then a low u32. A decoded value is frozen and owns its arrays.
 */
import { hexDigest, webCryptoDigest } from '../workbook-command/digest';
import type { DigestPort } from '../workbook-command/types';
import {
  CALCULATION_JOBS,
  CALC_MODES,
  DEFAULT_CALCULATION_REQUEST_LIMITS,
  calculationRequestLimits,
  SCOPE_KINDS,
  type CalculationRequest,
  type CalculationRequestLimits,
  type CalculationRevision,
  type CalculationScope,
  type TargetArea,
} from '../workbook-calculation/request/types';
import {
  canonicalAreas,
  validateCalculationRequest,
} from '../workbook-calculation/request/validate';
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import { MAX_SHEETS } from '../workbook/protocol';

const MAGIC_CONTENT = 0x5843_4c51; // "XCLQ"
const MAGIC_COMMAND = 0x5843_4c43; // "XCLC"
const VERSION = 1;
const GENERATION_BYTES = 16;
const AREA_BYTES = 16;
const REVISION_AT = 24;
const FLAG_ALL_FORMULAS = 1;
const U53_HIGH_MAX = 0x1f_ffff;

/** The bytes of a content before its target areas. */
export const CALCULATION_CONTENT_FIXED_BYTES = 32;
/** The bytes of a command before its content. */
export const CALCULATION_COMMAND_FIXED_BYTES = 32;
/** The most bytes of a command: the fixed parts and the most target areas of the defaults. */
export const CALCULATION_COMMAND_MAX_BYTES =
  CALCULATION_COMMAND_FIXED_BYTES +
  CALCULATION_CONTENT_FIXED_BYTES +
  DEFAULT_CALCULATION_REQUEST_LIMITS.maxTargetAreas * AREA_BYTES;

/** The prefix of a coalescing key, with the content version. */
export const COALESCING_KEY_PREFIX = 'calc1:';

/** The session fields that a command adds to its content. */
export interface CalculationCommand {
  readonly request: CalculationRequest;
  /** The writer lease token: a positive safe integer. */
  readonly writerToken: number;
  /** The open generation of the session: 32 lowercase hexadecimal characters. */
  readonly generation: string;
}

/** The identity of one request content. */
export interface CalculationIdentity {
  /** SHA-256 of the content, 64 lowercase hexadecimal characters. */
  readonly contentDigest: string;
  /** `COALESCING_KEY_PREFIX` and the SHA-256 of the content without its revision. */
  readonly coalescingKey: string;
}

const isInt = (v: unknown, min: number, max: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min && v <= max;
const codeOf = <T>(list: readonly T[], value: unknown): number => list.indexOf(value as T) + 1;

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

// ---- Content ------------------------------------------------------------------------------------

/** The canonical content of a request, or null when `validateCalculationRequest` refuses it. */
export function encodeCalculationContent(
  value: unknown,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): Uint8Array | null {
  const read = validateCalculationRequest(value, limits);
  if (!read.ok) return null;
  const r = read.request;
  const s = r.scope;
  const areas = s.kind === 'area' ? s.areas : [];
  const out = new Uint8Array(CALCULATION_CONTENT_FIXED_BYTES + areas.length * AREA_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_CONTENT);
  out[4] = VERSION;
  out[5] = codeOf(CALCULATION_JOBS, r.job);
  out[6] = codeOf(CALC_MODES, r.mode);
  out[7] = codeOf(SCOPE_KINDS, s.kind);
  out[8] = s.kind === 'sheet' && s.allFormulas ? FLAG_ALL_FORMULAS : 0;
  view.setUint16(10, areas.length);
  if (s.kind === 'sheet' || s.kind === 'cell' || s.kind === 'area') view.setUint32(12, s.sheet);
  if (s.kind === 'cell') {
    view.setUint32(16, s.row);
    view.setUint32(20, s.col);
  }
  writeU53(view, REVISION_AT, r.revision);
  areas.forEach((a, i) => {
    const at = CALCULATION_CONTENT_FIXED_BYTES + i * AREA_BYTES;
    view.setUint32(at, a.r0);
    view.setUint32(at + 4, a.c0);
    view.setUint32(at + 8, a.r1);
    view.setUint32(at + 12, a.c1);
  });
  return out;
}

/** The request of exactly one canonical content, read from `bytes` at `from`; or null. */
function readContent(
  bytes: Uint8Array,
  from: number,
  limits: CalculationRequestLimits
): CalculationRequest | null {
  const size = bytes.byteLength - from;
  if (size < CALCULATION_CONTENT_FIXED_BYTES) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset + from, size);
  const at = (i: number) => bytes[from + i]!;
  if (view.getUint32(0) !== MAGIC_CONTENT || at(4) !== VERSION || at(9) !== 0) return null;
  const job = CALCULATION_JOBS[at(5) - 1];
  const mode = CALC_MODES[at(6) - 1];
  const kind = SCOPE_KINDS[at(7) - 1];
  const flags = at(8);
  const count = view.getUint16(10);
  const sheet = view.getUint32(12);
  const row = view.getUint32(16);
  const col = view.getUint32(20);
  const revision = readU53(view, REVISION_AT);
  if (job === undefined || mode === undefined || kind === undefined) return null;
  if (!isInt(revision, 1, Number.MAX_SAFE_INTEGER)) return null;
  if (size !== CALCULATION_CONTENT_FIXED_BYTES + count * AREA_BYTES) return null;
  if (flags !== 0 && !(kind === 'sheet' && flags === FLAG_ALL_FORMULAS)) return null;
  const sheeted = kind === 'sheet' || kind === 'cell' || kind === 'area';
  if (sheeted ? sheet >= MAX_SHEETS : sheet !== 0) return null;
  if (kind === 'cell' ? row >= MAX_ROWS || col >= MAX_COLS : row !== 0 || col !== 0) return null;
  if (kind === 'area' ? count < 1 || count > limits.maxTargetAreas : count !== 0) return null;
  let scope: CalculationScope;
  if (kind === 'workbook' || kind === 'full' || kind === 'rebuild') scope = Object.freeze({ kind });
  else if (kind === 'sheet')
    scope = Object.freeze({ kind, sheet, allFormulas: flags === FLAG_ALL_FORMULAS });
  else if (kind === 'cell') scope = Object.freeze({ kind, sheet, row, col });
  else {
    const areas: TargetArea[] = [];
    for (let i = 0; i < count; i += 1) {
      const o = CALCULATION_CONTENT_FIXED_BYTES + i * AREA_BYTES;
      const a = {
        r0: view.getUint32(o),
        c0: view.getUint32(o + 4),
        r1: view.getUint32(o + 8),
        c1: view.getUint32(o + 12),
      };
      if (a.r1 >= MAX_ROWS || a.c1 >= MAX_COLS || a.r0 > a.r1 || a.c0 > a.c1) return null;
      const last = areas[areas.length - 1];
      const order =
        last === undefined
          ? -1
          : last.r0 - a.r0 || last.c0 - a.c0 || last.r1 - a.r1 || last.c1 - a.c1;
      // Strictly ascending: one order, so one encoding and no duplicate.
      if (order >= 0) return null;
      areas.push(Object.freeze(a));
    }
    scope = canonicalAreas(sheet, areas);
    // A single single-cell area is spelled `cell`.
    if (scope.kind !== 'area') return null;
  }
  return Object.freeze({ revision: revision as CalculationRevision, job, mode, scope });
}

/** The request of one canonical content, or null for anything but its exact encoding. */
export function decodeCalculationContent(
  b: Uint8Array,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): CalculationRequest | null {
  if (!(b instanceof Uint8Array)) return null;
  const accepted = calculationRequestLimits(limits);
  if (
    !accepted ||
    b.byteLength > CALCULATION_CONTENT_FIXED_BYTES + accepted.maxTargetAreas * AREA_BYTES
  )
    return null;
  return readContent(Uint8Array.from(b), 0, accepted);
}

// ---- Command ------------------------------------------------------------------------------------

/** The body of a calculation job, or null for a value outside its rules. */
export function encodeCalculationCommand(
  v: CalculationCommand,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): Uint8Array | null {
  try {
    if (typeof v !== 'object' || v === null) return null;
    const { request, writerToken, generation } = v;
    const id = hexBytes(generation, GENERATION_BYTES);
    if (id === null || !isInt(writerToken, 1, Number.MAX_SAFE_INTEGER)) return null;
    const content = encodeCalculationContent(request, limits);
    if (content === null) return null;
    const out = new Uint8Array(CALCULATION_COMMAND_FIXED_BYTES + content.byteLength);
    const view = new DataView(out.buffer);
    view.setUint32(0, MAGIC_COMMAND);
    out[4] = VERSION;
    writeU53(view, 8, writerToken);
    out.set(id, 16);
    out.set(content, CALCULATION_COMMAND_FIXED_BYTES);
    return out;
  } catch {
    return null;
  }
}

/**
 * The command of `b` and its content bytes (an owned copy, the identity input), or null for
 * anything but its exact canonical encoding.
 */
export function decodeCalculationCommand(
  b: Uint8Array,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): { readonly command: CalculationCommand; readonly content: Uint8Array } | null {
  if (!(b instanceof Uint8Array)) return null;
  const accepted = calculationRequestLimits(limits);
  if (!accepted) return null;
  const most =
    CALCULATION_COMMAND_FIXED_BYTES +
    CALCULATION_CONTENT_FIXED_BYTES +
    accepted.maxTargetAreas * AREA_BYTES;
  if (b.byteLength < CALCULATION_COMMAND_FIXED_BYTES || b.byteLength > most) return null;
  const bytes = Uint8Array.from(b);
  const view = new DataView(bytes.buffer);
  if (view.getUint32(0) !== MAGIC_COMMAND || bytes[4] !== VERSION) return null;
  if (bytes[5] !== 0 || bytes[6] !== 0 || bytes[7] !== 0) return null;
  const writerToken = readU53(view, 8);
  if (!isInt(writerToken, 1, Number.MAX_SAFE_INTEGER)) return null;
  const request = readContent(bytes, CALCULATION_COMMAND_FIXED_BYTES, accepted);
  if (request === null) return null;
  return Object.freeze({
    command: Object.freeze({
      request,
      writerToken,
      generation: hexText(bytes, 16, GENERATION_BYTES),
    }),
    content: bytes.slice(CALCULATION_COMMAND_FIXED_BYTES),
  });
}

// ---- Identity -----------------------------------------------------------------------------------

/**
 * The identity of one canonical content, through the digest port. Null when the bytes are not a
 * canonical content or the port fails: nothing is scheduled without an identity. The port gets
 * owned copies, so it cannot change the bytes.
 */
export async function calculationIdentity(
  content: Uint8Array,
  port: DigestPort = webCryptoDigest,
  limits: CalculationRequestLimits = DEFAULT_CALCULATION_REQUEST_LIMITS
): Promise<CalculationIdentity | null> {
  if (decodeCalculationContent(content, limits) === null) return null;
  const own = Uint8Array.from(content);
  const keyed = Uint8Array.from(own);
  keyed.fill(0, REVISION_AT, REVISION_AT + 8);
  let full: unknown;
  let key: unknown;
  try {
    full = await port(own);
    key = await port(keyed);
  } catch {
    return null;
  }
  const contentDigest = hexDigest(full);
  const keyDigest = hexDigest(key);
  if (contentDigest === null || keyDigest === null) return null;
  return Object.freeze({ contentDigest, coalescingKey: COALESCING_KEY_PREFIX + keyDigest });
}
