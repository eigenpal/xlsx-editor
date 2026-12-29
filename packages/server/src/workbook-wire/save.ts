/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The save command and the save reply header between the supervisor and a workbook writer worker
 * (server task 2.4; design section 5, "Save and recovery"). Internal to the server. Pure codecs: no
 * I/O, no clock, no state, nothing that reads or writes a workbook.
 *
 * - **Save command** (`SAVE_COMMAND_BYTES`, the job channel body of command `save`): the pinned
 *   revision, the 16-byte open generation, the writer lease token, the output bound, the save kind
 *   and whether the host confirmed a result of the revision.
 * - **Save header** (`SAVE_HEADER_BYTES`, fixed): the first bytes of every `ok` reply of command
 *   `save`. A saved header is followed by exactly `bytes` bytes of the file; a refused header by
 *   nothing. It carries counts, fixed codes, the SHA-256 of the file and at most
 *   `SAVE_MAX_LISTED` cell positions (0-based sheet position, row and column) with a fixed reason:
 *   never a name, a value, a formula or any other workbook content.
 *
 * Canonical and fail closed: each layout has one encoding. Big endian, as `write.ts`. Each decoder
 * checks the magic, the version, the tag, every reserved byte, each code against its fixed list,
 * each number against its range, the relations between the fields and the exact length, and
 * refuses with `null`. Each encoder refuses a value outside the same rules with `null`, so a
 * decoded value always encodes to the same bytes. Numbers that can pass 2^32 travel as U53: a high
 * u32 at most 0x1fffff, then a low u32. A decoded value is frozen and owns its arrays.
 */
import { UNSUPPORTED_REASONS, type UnsupportedReason } from '../formula-engine/reasons';
import type {
  CopyFailure,
  CopyKind,
  CopyOffer,
  CopyPosition,
  SaveCommand,
  SaveHeader,
} from './save-types';

/** The most bytes of a saved file: one temporary save slot (design section 6). */
const SAVE_MAX_FILE_BYTES = 1024 * 1024 * 1024;
/** The most cell positions that a saved header lists. */
const SAVE_MAX_LISTED = 256;
/** The largest 0-based sheet position, row and column of a listed position. */
const SAVE_MAX_SHEET = 65_534;
const SAVE_MAX_ROW = 1_048_575;
const SAVE_MAX_COL = 16_383;

const MAGIC_COMMAND = 0x5853_5643; // "XSVC"
const MAGIC_HEADER = 0x5853_5648; // "XSVH"
const VERSION = 1;
const TAG_SAVED = 1;
const TAG_REFUSED = 2;
const GENERATION_BYTES = 16;
const DIGEST_BYTES = 32;
const FIXED_BYTES = 128;
const POSITION_BYTES = 16;

/** The bytes of a save command. */
export const SAVE_COMMAND_BYTES = 48;
/** The bytes of a save header: the fixed part and `SAVE_MAX_LISTED` position slots. */
export const SAVE_HEADER_BYTES = FIXED_BYTES + SAVE_MAX_LISTED * POSITION_BYTES;

const KINDS: readonly CopyKind[] = [
  'plain',
  'stale-save',
  'calculate-and-save',
  'after-calculation',
];
const CACHES = ['none', 'current', 'kept'] as const;
const FAILURES: readonly CopyFailure[] = [
  'calculation-required',
  'unattended-stale',
  'calculation-failed',
  'calculation-unavailable',
  'stale-revision',
  'lease-lost',
  'busy',
  'too-large',
  'unsupported',
  'save-failed',
];
const OFFERS: readonly CopyOffer[] = ['calculate-and-save', 'stale-save'];
/** The failures that can offer a choice, with the offers each allows. */
const OFFERS_OF: ReadonlyMap<CopyFailure, readonly CopyOffer[]> = new Map([
  ['calculation-required', OFFERS],
  ['calculation-failed', OFFERS],
  ['calculation-unavailable', ['stale-save']],
]);

const U53_HIGH_MAX = 0x1f_ffff;
const U32_MAX = 0xffff_ffff;

const isInt = (v: unknown, min: number, max: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min && v <= max;
const isCount = (v: unknown): v is number => isInt(v, 0, Number.MAX_SAFE_INTEGER);

/** The 1-based code of `value` in `list`, or 0 when it is not there. */
const codeOf = <T>(list: readonly T[], value: unknown): number => list.indexOf(value as T) + 1;

function writeU53(view: DataView, at: number, n: number): void {
  view.setUint32(at, Math.floor(n / 2 ** 32));
  view.setUint32(at + 4, n >>> 0);
}

/** A U53, or -1 when the high word passes 0x1fffff. */
function readU53(view: DataView, at: number): number {
  const high = view.getUint32(at);
  return high > U53_HIGH_MAX ? -1 : high * 2 ** 32 + view.getUint32(at + 4);
}

const HEX = '0123456789abcdef';

/** The bytes of `n` lowercase hex digits, or null. */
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

/** True when every byte of `bytes` in [from, to) is zero. */
function zeroFrom(bytes: Uint8Array, from: number, to: number): boolean {
  for (let i = from; i < to; i += 1) if (bytes[i] !== 0) return false;
  return true;
}

// ---- Command -------------------------------------------------------------------------------------

/** The command fields, each read once and checked, or null. */
function checkedCommand(v: SaveCommand) {
  if (typeof v !== 'object' || v === null) return null;
  const { revision, generation, writerToken, maxOutputBytes, kind, unattended, calculated } = v;
  const id = hexBytes(generation, GENERATION_BYTES);
  const k = codeOf(KINDS, kind);
  if (!isInt(revision, 1, U32_MAX) || id === null || k === 0 || typeof unattended !== 'boolean')
    return null;
  if (typeof calculated !== 'boolean') return null;
  if (!isInt(writerToken, 1, Number.MAX_SAFE_INTEGER)) return null;
  if (!isInt(maxOutputBytes, 1, SAVE_MAX_FILE_BYTES)) return null;
  return { revision, id, writerToken, maxOutputBytes, k, unattended, calculated };
}

/** The body of command `save`, or null for a value outside its rules. */
export function encodeSaveCommand(v: SaveCommand): Uint8Array | null {
  const c = checkedCommand(v);
  if (c === null) return null;
  const out = new Uint8Array(SAVE_COMMAND_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_COMMAND);
  out[4] = VERSION;
  out[5] = c.k;
  out[6] = c.unattended ? 1 : 0;
  out[7] = c.calculated ? 1 : 0;
  view.setUint32(8, c.revision);
  writeU53(view, 16, c.writerToken);
  writeU53(view, 24, c.maxOutputBytes);
  out.set(c.id, 32);
  return out;
}

/** The save command of `b`, or null for anything but its exact canonical encoding. */
export function decodeSaveCommand(b: Uint8Array): SaveCommand | null {
  if (!(b instanceof Uint8Array) || b.byteLength !== SAVE_COMMAND_BYTES) return null;
  const bytes = Uint8Array.from(b);
  const view = new DataView(bytes.buffer);
  if (view.getUint32(0) !== MAGIC_COMMAND || bytes[4] !== VERSION) return null;
  if (bytes[6]! > 1 || bytes[7]! > 1 || view.getUint32(12) !== 0) return null;
  const value: SaveCommand = {
    revision: view.getUint32(8),
    generation: hexText(bytes, 32, GENERATION_BYTES),
    writerToken: readU53(view, 16),
    maxOutputBytes: readU53(view, 24),
    kind: KINDS[bytes[5]! - 1]!,
    unattended: bytes[6] === 1,
    calculated: bytes[7] === 1,
  };
  return checkedCommand(value) === null ? null : Object.freeze(value);
}

// ---- Header --------------------------------------------------------------------------------------

/** The positions, checked: in range, known reasons, strictly ascending (so no duplicate). */
function checkedPositions(listed: unknown): readonly CopyPosition[] | null {
  if (!Array.isArray(listed) || listed.length > SAVE_MAX_LISTED) return null;
  const out: CopyPosition[] = [];
  let last = -1;
  for (const p of listed as readonly unknown[]) {
    if (typeof p !== 'object' || p === null) return null;
    const { sheet, row, col, reason } = p as CopyPosition;
    if (!isInt(sheet, 0, SAVE_MAX_SHEET) || !isInt(row, 0, SAVE_MAX_ROW)) return null;
    if (!isInt(col, 0, SAVE_MAX_COL) || codeOf(UNSUPPORTED_REASONS, reason) === 0) return null;
    // Sheet order, then row, then column: one order, so one encoding and no repeated cell.
    const key = (sheet * (SAVE_MAX_ROW + 1) + row) * (SAVE_MAX_COL + 1) + col;
    if (key <= last) return null;
    last = key;
    out.push(Object.freeze({ sheet, row, col, reason }));
  }
  return Object.freeze(out);
}

/** The offers, checked: known, no repeat, and allowed for `failure`. */
function checkedOffers(failure: CopyFailure, offers: unknown): readonly CopyOffer[] | null {
  if (!Array.isArray(offers)) return null;
  const allowed = OFFERS_OF.get(failure) ?? [];
  const out: CopyOffer[] = [];
  for (const o of offers as readonly unknown[]) {
    if (!allowed.includes(o as CopyOffer) || out.includes(o as CopyOffer)) return null;
    out.push(o as CopyOffer);
  }
  return Object.freeze(out);
}

/**
 * The header fields, each read once and checked, or null. The shapes of a save copy: `none` (the
 * checkpoint bytes) has no flags, no writes, no plan and nothing uncached; `current` and `kept`
 * record their flags; `kept` always records incomplete calculation with no unresolved count; a
 * complete file has no unresolved cell; a listed position is one of the unresolved cells.
 */
function checkedHeader(v: SaveHeader): SaveHeader | null {
  if (typeof v !== 'object' || v === null) return null;
  const { ok, revision } = v;
  if (!isInt(revision, 1, U32_MAX)) return null;
  if (ok === false) {
    const { failure, offers } = v;
    if (codeOf(FAILURES, failure) === 0) return null;
    const checked = checkedOffers(failure, offers);
    return checked === null ? null : Object.freeze({ ok, revision, failure, offers: checked });
  }
  if (ok !== true) return null;
  const { caches, incomplete, written, unresolved, listed, uncached, bytes, sha256 } = v;
  if (codeOf(CACHES, caches) === 0 || !isCount(written) || !isCount(uncached)) return null;
  if (incomplete !== null && typeof incomplete !== 'boolean') return null;
  if (unresolved !== null && !isCount(unresolved)) return null;
  if (!isInt(bytes, 1, SAVE_MAX_FILE_BYTES) || hexBytes(sha256, DIGEST_BYTES) === null) return null;
  const positions = checkedPositions(listed);
  if (positions === null) return null;
  if (unresolved !== null && positions.length > unresolved) return null;
  if (caches === 'none') {
    if (incomplete !== null || written !== 0 || unresolved !== null || uncached !== 0) return null;
    if (positions.length !== 0) return null;
  } else if (incomplete === null) return null;
  if (caches === 'kept' && (incomplete !== true || unresolved !== null || positions.length !== 0))
    return null;
  if (incomplete === false && (unresolved !== 0 || positions.length !== 0)) return null;
  return Object.freeze({
    ok,
    revision,
    caches,
    incomplete,
    written,
    unresolved,
    listed: positions,
    uncached,
    bytes,
    sha256,
  });
}

const flagByte = (f: boolean | null) => (f === null ? 0 : f ? 2 : 1);

/** The fixed header of a save reply, or null for a value outside its rules. */
export function encodeSaveHeader(v: SaveHeader): Uint8Array | null {
  const h = checkedHeader(v);
  if (h === null) return null;
  const out = new Uint8Array(SAVE_HEADER_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC_HEADER);
  out[4] = VERSION;
  view.setUint32(8, h.revision);
  if (!h.ok) {
    out[5] = TAG_REFUSED;
    out[16] = codeOf(FAILURES, h.failure);
    out[17] = h.offers.length;
    h.offers.forEach((o, i) => (out[18 + i] = codeOf(OFFERS, o)));
    return out;
  }
  out[5] = TAG_SAVED;
  out[16] = codeOf(CACHES, h.caches);
  out[17] = flagByte(h.incomplete);
  out[18] = h.unresolved === null ? 0 : 1;
  view.setUint16(20, h.listed.length);
  writeU53(view, 24, h.written);
  writeU53(view, 32, h.unresolved ?? 0);
  writeU53(view, 40, h.uncached);
  writeU53(view, 48, h.bytes);
  out.set(hexBytes(h.sha256, DIGEST_BYTES)!, 56);
  h.listed.forEach((p, i) => {
    const at = FIXED_BYTES + i * POSITION_BYTES;
    view.setUint32(at, p.sheet);
    view.setUint32(at + 4, p.row);
    view.setUint32(at + 8, p.col);
    out[at + 12] = codeOf(UNSUPPORTED_REASONS, p.reason);
  });
  return out;
}

/** The save header of `b`, or null for anything but its exact canonical encoding. */
export function decodeSaveHeader(b: Uint8Array): SaveHeader | null {
  if (!(b instanceof Uint8Array) || b.byteLength !== SAVE_HEADER_BYTES) return null;
  const bytes = Uint8Array.from(b);
  const view = new DataView(bytes.buffer);
  if (view.getUint32(0) !== MAGIC_HEADER || bytes[4] !== VERSION) return null;
  if (bytes[6] !== 0 || bytes[7] !== 0 || view.getUint32(12) !== 0) return null;
  const revision = view.getUint32(8);
  if (bytes[5] === TAG_REFUSED) {
    const count = bytes[17]!;
    if (count > OFFERS.length || !zeroFrom(bytes, 18 + count, SAVE_HEADER_BYTES)) return null;
    const offers: CopyOffer[] = [];
    for (let i = 0; i < count; i += 1) {
      const o = OFFERS[bytes[18 + i]! - 1];
      if (o === undefined) return null;
      offers.push(o);
    }
    const failure = FAILURES[bytes[16]! - 1];
    if (failure === undefined) return null;
    return checkedHeader({ ok: false, revision, failure, offers });
  }
  if (bytes[5] !== TAG_SAVED) return null;
  const caches = CACHES[bytes[16]! - 1];
  const flag = bytes[17]!;
  const hasUnresolved = bytes[18]!;
  const count = view.getUint16(20);
  if (caches === undefined || flag > 2 || hasUnresolved > 1 || bytes[19] !== 0) return null;
  if (view.getUint16(22) !== 0 || count > SAVE_MAX_LISTED) return null;
  if (!zeroFrom(bytes, 88, FIXED_BYTES)) return null;
  const unresolvedValue = readU53(view, 32);
  if (hasUnresolved === 0 && unresolvedValue !== 0) return null;
  const listed: CopyPosition[] = [];
  for (let i = 0; i < count; i += 1) {
    const at = FIXED_BYTES + i * POSITION_BYTES;
    if (!zeroFrom(bytes, at + 13, at + POSITION_BYTES)) return null;
    const reason: UnsupportedReason | undefined = UNSUPPORTED_REASONS[bytes[at + 12]! - 1];
    if (reason === undefined) return null;
    listed.push({
      sheet: view.getUint32(at),
      row: view.getUint32(at + 4),
      col: view.getUint32(at + 8),
      reason,
    });
  }
  if (!zeroFrom(bytes, FIXED_BYTES + count * POSITION_BYTES, SAVE_HEADER_BYTES)) return null;
  return checkedHeader({
    ok: true,
    revision,
    caches,
    incomplete: flag === 0 ? null : flag === 2,
    written: readU53(view, 24),
    unresolved: hasUnresolved === 0 ? null : unresolvedValue,
    listed,
    uncached: readU53(view, 40),
    bytes: readU53(view, 48),
    sha256: hexText(bytes, 56, DIGEST_BYTES),
  });
}
