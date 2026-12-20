/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The write and confirm envelopes between the supervisor and a workbook writer worker. Internal to
 * the server. Pure codecs: no I/O, no clock, no state, and no call into the command processor or
 * the journal. Nothing here evaluates a formula.
 *
 * - **Write request**: the raw command bytes, exactly as the command decoder takes them
 *   (`workbook-command/decode.ts`). The supervisor checks only their length and never parses
 *   them; the worker's processor decodes them.
 * - **Write reply**: the answer of `CommandProcessor.prepare`, one of `prepared`, `duplicate` or
 *   `refused`. The supervisor reads only compact host fields: the receipt numbers, the content
 *   digest, fixed codes and counts. The journal record and the selection are opaque segments, of
 *   checked length, copied once.
 * - **Confirm request**: the request id and the durable journal sequence, fixed size. The
 *   committed revision travels in the handler context.
 * - **Confirm reply**: the committed open summary (`workbook/protocol.ts`) and the oldest
 *   retained journal sequence, or a fixed refusal code.
 *
 * Every byte from a worker is untrusted: each decoder checks a magic, a version, a tag, reserved
 * bytes, each code against its fixed list, each number against its range, the relations between
 * the receipt fields, and the exact total length. It refuses with a fixed fault code and never
 * echoes a value. Big endian, as `workbook/protocol.ts`. Numbers that can pass 2^32 (request ids,
 * revisions, sequences, counts) travel as U53: a high u32 at most 0x1fffff, then a low u32.
 */
import type { HistorySelection } from '@xlsx-editor.dev/core/store';
import { hexDigest, isContentDigest } from '../workbook-command/digest';
import {
  OPEN_SUMMARY_BYTES,
  decodeOpenSummary,
  encodeOpenSummary,
  type OpenReply,
} from '../workbook/protocol';
import {
  COMMAND_FIELDS,
  COMMAND_KINDS,
  CONFIRM_REFUSALS,
  HISTORY_EFFECTS,
  OUTCOMES,
  PROCESSOR_REFUSALS,
  STORE_CODES,
  byteCode,
  codeByte,
  type ConfirmRefusalCode,
  type ProcessorRefusalCode,
  type WriteOutcome,
} from './write-codes';
import { WRITE_SELECTION_MAX_BYTES, encodeWriteSelection } from './write-selection';
import type { CommandField, CommandKind } from '../workbook-command';
import type { HistoryEffect, WriterStoreCode } from '../workbook-writer/types';

export type { ConfirmRefusalCode, ProcessorRefusalCode } from './write-codes';
export { WRITE_SELECTION_MAX_BYTES, decodeWriteSelection } from './write-selection';

const KiB = 1024;

/** The most bytes of one raw command: the command decoder's default input limit. */
export const WRITE_INPUT_MAX_BYTES = 256 * KiB;
/** The most bytes of the journal record inside a prepared reply. */
export const WRITE_RECORD_MAX_BYTES = 384 * KiB;
/** The most bytes of one write reply. */
export const WRITE_REPLY_MAX_BYTES = 512 * KiB;
/** The bytes of a confirm request. */
export const CONFIRM_BODY_BYTES = 24;

const MAGIC_WRITE = 0x5857_5250; // "XWRP"
const MAGIC_CONFIRM_BODY = 0x5843_4642; // "XCFB"
const MAGIC_CONFIRM_REPLY = 0x5843_4652; // "XCFR"
const VERSION = 1;
const HEADER_BYTES = 8;
const DIGEST_BYTES = 32;
const RECEIPT_BYTES = 3 * 8 + 4 + DIGEST_BYTES;
const CHANGE_BYTES = 4 * 8 + 4;
const SEGMENTS_BYTES = 8;
const REFUSAL_BYTES = 4 + 8;
const PREPARED_FIXED = HEADER_BYTES + RECEIPT_BYTES + CHANGE_BYTES + SEGMENTS_BYTES;

/** The bytes of a confirmed reply and of a refused confirm reply. */
export const CONFIRM_REPLY_BYTES = HEADER_BYTES + 3 * 8 + OPEN_SUMMARY_BYTES;
export const CONFIRM_REFUSED_BYTES = HEADER_BYTES + REFUSAL_BYTES;

const TAG_PREPARED = 1;
const TAG_DUPLICATE = 2;
const TAG_REFUSED = 3;
const TAG_CONFIRMED = 1;
const TAG_CONFIRM_REFUSED = 2;

// ---- Types --------------------------------------------------------------------------------------

/** The receipt of one command, as the receipt window keeps it (`EditReceipt`). */
export interface WireReceipt {
  readonly requestId: number;
  readonly kind: CommandKind;
  readonly baseRevision: number;
  /** `baseRevision + 1` when accepted, `baseRevision` for a no-op. */
  readonly revision: number;
  readonly outcome: WriteOutcome;
  /** 64 lowercase hexadecimal characters. */
  readonly contentDigest: string;
}

/** What a prepared command changed: counts and fixed codes only, never a name or a value. */
export interface WireChange {
  readonly parts: number;
  readonly cells: number;
  readonly rows: number;
  readonly effects: number;
  readonly wholeWorkbook: boolean;
  readonly history: HistoryEffect;
  /** An undo or a redo whose inverse no longer applied: a no-op. */
  readonly stepRefused: WriterStoreCode | null;
}

/** A decoded write reply. `record` and `selection` are owned, opaque copies. */
export type WriteReply =
  | {
      readonly kind: 'prepared';
      readonly receipt: WireReceipt;
      readonly change: WireChange;
      /** The selection after the command (`write-selection.ts`), or `null`. */
      readonly selection: Uint8Array | null;
      /** The canonical journal record. The supervisor journals it unread. */
      readonly record: Uint8Array;
    }
  | { readonly kind: 'duplicate'; readonly receipt: WireReceipt }
  | WriteRefusal;

/** A definite refusal of a write: nothing was applied, and `revision` is the committed one. */
export interface WriteRefusal {
  readonly kind: 'refused';
  readonly code: ProcessorRefusalCode;
  readonly field: CommandField | null;
  /** Present exactly when `code` is `store-refused`. */
  readonly storeCode: WriterStoreCode | null;
  readonly revision: number;
}

/**
 * The outcome of `CommandProcessor.prepare`, as the worker passes it to `encodeWriteReply`. The
 * shape of the processor's union, with the selection as the history keeps it.
 */
export type WritePrepareOutcome =
  | {
      readonly kind: 'prepared';
      readonly receipt: WireReceipt;
      readonly record: Uint8Array;
      readonly change: {
        readonly changed: {
          readonly parts: number;
          readonly cells: number;
          readonly rows: number;
          readonly effects: number;
          readonly wholeWorkbook: boolean;
        };
        readonly history: HistoryEffect;
        readonly stepRefused: WriterStoreCode | null;
        readonly selection: HistorySelection | null;
      };
    }
  | { readonly kind: 'duplicate'; readonly receipt: WireReceipt }
  | {
      readonly kind: 'refused';
      readonly code: ProcessorRefusalCode;
      readonly field?: CommandField;
      readonly storeCode?: WriterStoreCode;
      readonly revision: number;
    };

export interface ConfirmBody {
  readonly requestId: number;
  /** The durable journal sequence of the committed record. */
  readonly sequence: number;
}

export type ConfirmReply =
  | {
      readonly kind: 'confirmed';
      readonly requestId: number;
      readonly sequence: number;
      /** The oldest journal sequence that the worker still retains, or `null` for none. */
      readonly oldestSequence: number | null;
      /** The committed workbook, with its revision. */
      readonly summary: OpenReply;
    }
  | { readonly kind: 'refused'; readonly code: ConfirmRefusalCode; readonly revision: number };

/** Why bytes are not a valid envelope. A fixed code, never a value of the input. */
export type WireFaultCode =
  | 'type'
  | 'length'
  | 'magic'
  | 'version'
  | 'tag'
  | 'reserved'
  | 'code'
  | 'number'
  | 'receipt'
  | 'change'
  | 'segment'
  | 'summary';

export interface WireFault {
  readonly kind: 'fault';
  readonly code: WireFaultCode;
}

// ---- Numbers ------------------------------------------------------------------------------------

const TWO_32 = 2 ** 32;

/** A positive safe integer. */
const isPositive = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 1;
const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

function putU53(view: DataView, at: number, v: number): void {
  view.setUint32(at, Math.floor(v / TWO_32));
  view.setUint32(at + 4, v % TWO_32);
}

/** A U53, or -1 when the high word passes 2^53. */
function getU53(view: DataView, at: number): number {
  const high = view.getUint32(at);
  if (high > 0x1f_ffff) return -1;
  return high * TWO_32 + view.getUint32(at + 4);
}

class Fault extends Error {
  constructor(readonly code: WireFaultCode) {
    super(code);
  }
}
const fail = (code: WireFaultCode): never => {
  throw new Fault(code);
};
const fault = (code: WireFaultCode): WireFault => Object.freeze({ kind: 'fault', code });

/**
 * An owned plain copy of `bytes[start, end)`. A decoded reply keeps no view of its input: the
 * caller can reuse that buffer, and `slice` on a `Buffer` would return a view of it.
 */
function ownedCopy(bytes: Uint8Array, start: number, end: number): Uint8Array {
  return new Uint8Array(bytes.subarray(start, end));
}

/** Runs a decoder: a `Fault` becomes its fault result, any other error stays an error. */
function decoding<T>(run: () => T): T | WireFault {
  try {
    return run();
  } catch (error) {
    if (error instanceof Fault) return fault(error.code);
    throw error;
  }
}

function header(bytes: unknown, magic: number): DataView {
  if (!(bytes instanceof Uint8Array)) return fail('type');
  if (bytes.length < HEADER_BYTES) return fail('length');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== magic) return fail('magic');
  if (view.getUint8(4) !== VERSION) return fail('version');
  if (view.getUint16(6) !== 0) return fail('reserved');
  return view;
}

function writeHeader(view: DataView, magic: number, tag: number): void {
  view.setUint32(0, magic);
  view.setUint8(4, VERSION);
  view.setUint8(5, tag);
  view.setUint16(6, 0);
}

// ---- Write request ------------------------------------------------------------------------------

/** Whether `bytes` can be a write request: raw command bytes within the input limit. */
export function isWriteBody(bytes: unknown): bytes is Uint8Array {
  return bytes instanceof Uint8Array && bytes.length >= 1 && bytes.length <= WRITE_INPUT_MAX_BYTES;
}

// ---- Receipt and change -------------------------------------------------------------------------

/** Whether a receipt has valid numbers, codes and digest, with its revision rule. */
export function isWireReceipt(r: unknown): r is WireReceipt {
  if (typeof r !== 'object' || r === null) return false;
  const v = r as Partial<Record<keyof WireReceipt, unknown>>;
  return (
    isPositive(v.requestId) &&
    (COMMAND_KINDS as readonly unknown[]).includes(v.kind) &&
    isPositive(v.baseRevision) &&
    (OUTCOMES as readonly unknown[]).includes(v.outcome) &&
    v.revision === (v.outcome === 'accepted' ? v.baseRevision + 1 : v.baseRevision) &&
    isPositive(v.revision) &&
    isContentDigest(v.contentDigest)
  );
}

/**
 * Whether a change agrees with its receipt, as the writer makes it:
 * - an edit adds a history entry exactly when it is accepted, and has no step refusal;
 * - an undo or a redo moves its entry, or, when its inverse no longer applies, is a no-op with
 *   the store's code and a cleared (or already empty) history;
 * - a no-op changes nothing: every count is 0.
 */
export function changeAgrees(receipt: WireReceipt, c: WireChange): boolean {
  const counts = [c.parts, c.cells, c.rows, c.effects];
  if (!counts.every(isCount) || typeof c.wholeWorkbook !== 'boolean') return false;
  if (c.stepRefused !== null && !(STORE_CODES as readonly unknown[]).includes(c.stepRefused))
    return false;
  const accepted = receipt.outcome === 'accepted';
  if (!accepted && (counts.some((n) => n !== 0) || c.wholeWorkbook)) return false;
  if (receipt.kind === 'edit')
    return c.stepRefused === null && c.history === (accepted ? 'added' : 'unchanged');
  if (c.stepRefused === null) return c.history === 'moved';
  return !accepted && (c.history === 'cleared' || c.history === 'unchanged');
}

function putReceipt(view: DataView, bytes: Uint8Array, at: number, r: WireReceipt): void {
  putU53(view, at, r.requestId);
  putU53(view, at + 8, r.baseRevision);
  putU53(view, at + 16, r.revision);
  view.setUint8(at + 24, codeByte(COMMAND_KINDS, r.kind));
  view.setUint8(at + 25, codeByte(OUTCOMES, r.outcome));
  view.setUint16(at + 26, 0);
  for (let i = 0; i < DIGEST_BYTES; i += 1)
    bytes[at + 28 + i] = Number.parseInt(r.contentDigest.slice(2 * i, 2 * i + 2), 16);
}

function readReceipt(view: DataView, bytes: Uint8Array, at: number): WireReceipt {
  const kind = byteCode(COMMAND_KINDS, view.getUint8(at + 24));
  const outcome = byteCode(OUTCOMES, view.getUint8(at + 25));
  if (kind == null || outcome == null) return fail('code');
  if (view.getUint16(at + 26) !== 0) return fail('reserved');
  const receipt = {
    requestId: getU53(view, at),
    kind,
    baseRevision: getU53(view, at + 8),
    revision: getU53(view, at + 16),
    outcome,
    contentDigest: hexDigest(bytes.subarray(at + 28, at + 28 + DIGEST_BYTES)) ?? '',
  };
  return isWireReceipt(receipt) ? Object.freeze(receipt) : fail('receipt');
}

// ---- Write reply --------------------------------------------------------------------------------

/**
 * The write reply of a processor outcome, worker side. `null` when the outcome breaks the
 * contract (a receipt or change that does not agree, a code outside its list, a store code on
 * another refusal, a selection that the history would not keep) or a segment or the reply passes
 * its limit. The worker then treats the command as failed; it never sends a partial reply.
 */
export function encodeWriteReply(outcome: WritePrepareOutcome): Uint8Array | null {
  switch (outcome?.kind) {
    case 'prepared': {
      const { receipt, record, change } = outcome;
      if (!isWireReceipt(receipt)) return null;
      const wire: WireChange = {
        ...change.changed,
        history: change.history,
        stepRefused: change.stepRefused,
      };
      if (!changeAgrees(receipt, wire)) return null;
      if (!(record instanceof Uint8Array) || record.length < 1) return null;
      if (record.length > WRITE_RECORD_MAX_BYTES) return null;
      const selection = change.selection === null ? null : encodeWriteSelection(change.selection);
      if (change.selection !== null && selection === null) return null;
      const selectionBytes = selection?.length ?? 0;
      // The limits keep the largest reply below WRITE_REPLY_MAX_BYTES (a test checks it); this
      // bound holds should a limit change.
      const total = PREPARED_FIXED + selectionBytes + record.length;
      if (total > WRITE_REPLY_MAX_BYTES) return null;
      const out = new Uint8Array(total);
      const view = new DataView(out.buffer);
      writeHeader(view, MAGIC_WRITE, TAG_PREPARED);
      putReceipt(view, out, HEADER_BYTES, receipt);
      let at = HEADER_BYTES + RECEIPT_BYTES;
      for (const n of [wire.parts, wire.cells, wire.rows, wire.effects]) {
        putU53(view, at, n);
        at += 8;
      }
      view.setUint8(at, wire.wholeWorkbook ? 1 : 0);
      view.setUint8(at + 1, codeByte(HISTORY_EFFECTS, wire.history));
      view.setUint8(at + 2, codeByte(STORE_CODES, wire.stepRefused));
      view.setUint8(at + 3, 0);
      at += 4;
      view.setUint32(at, selectionBytes);
      view.setUint32(at + 4, record.length);
      at += SEGMENTS_BYTES;
      if (selection !== null) out.set(selection, at);
      out.set(record, at + selectionBytes);
      return out;
    }
    case 'duplicate': {
      if (!isWireReceipt(outcome.receipt)) return null;
      const out = new Uint8Array(HEADER_BYTES + RECEIPT_BYTES);
      const view = new DataView(out.buffer);
      writeHeader(view, MAGIC_WRITE, TAG_DUPLICATE);
      putReceipt(view, out, HEADER_BYTES, outcome.receipt);
      return out;
    }
    case 'refused': {
      const code = codeByte(PROCESSOR_REFUSALS, outcome.code);
      const field = codeByte(COMMAND_FIELDS, outcome.field ?? null);
      const store = codeByte(STORE_CODES, outcome.storeCode ?? null);
      if (code < 1 || field < 0 || store < 0 || !isPositive(outcome.revision)) return null;
      if ((outcome.code === 'store-refused') !== store > 0) return null;
      const out = new Uint8Array(HEADER_BYTES + REFUSAL_BYTES);
      const view = new DataView(out.buffer);
      writeHeader(view, MAGIC_WRITE, TAG_REFUSED);
      view.setUint8(8, code);
      view.setUint8(9, field);
      view.setUint8(10, store);
      view.setUint8(11, 0);
      putU53(view, 12, outcome.revision);
      return out;
    }
    default:
      return null;
  }
}

/**
 * The write reply of untrusted worker bytes, supervisor side. Checks every host field and length;
 * the record and the selection are copied out unread. A fault code names what failed.
 */
export function decodeWriteReply(bytes: Uint8Array): WriteReply | WireFault {
  return decoding(() => {
    const view = header(bytes, MAGIC_WRITE);
    if (bytes.length > WRITE_REPLY_MAX_BYTES) return fail('length');
    switch (view.getUint8(5)) {
      case TAG_PREPARED: {
        if (bytes.length < PREPARED_FIXED) return fail('length');
        const receipt = readReceipt(view, bytes, HEADER_BYTES);
        let at = HEADER_BYTES + RECEIPT_BYTES;
        const counts: number[] = [];
        for (let i = 0; i < 4; i += 1) {
          const n = getU53(view, at);
          if (n < 0) return fail('number');
          counts.push(n);
          at += 8;
        }
        const flags = view.getUint8(at);
        const history = byteCode(HISTORY_EFFECTS, view.getUint8(at + 1));
        const stepRefused = byteCode(STORE_CODES, view.getUint8(at + 2));
        if (flags > 1 || view.getUint8(at + 3) !== 0) return fail('reserved');
        if (history == null || stepRefused === undefined) return fail('code');
        const change: WireChange = Object.freeze({
          parts: counts[0]!,
          cells: counts[1]!,
          rows: counts[2]!,
          effects: counts[3]!,
          wholeWorkbook: flags === 1,
          history,
          stepRefused,
        });
        if (!changeAgrees(receipt, change)) return fail('change');
        at += 4;
        const selectionBytes = view.getUint32(at);
        const recordBytes = view.getUint32(at + 4);
        at += SEGMENTS_BYTES;
        if (selectionBytes > WRITE_SELECTION_MAX_BYTES) return fail('segment');
        if (recordBytes < 1 || recordBytes > WRITE_RECORD_MAX_BYTES) return fail('segment');
        if (bytes.length !== at + selectionBytes + recordBytes) return fail('length');
        return Object.freeze({
          kind: 'prepared',
          receipt,
          change,
          selection: selectionBytes === 0 ? null : ownedCopy(bytes, at, at + selectionBytes),
          record: ownedCopy(bytes, at + selectionBytes, bytes.length),
        });
      }
      case TAG_DUPLICATE: {
        if (bytes.length !== HEADER_BYTES + RECEIPT_BYTES) return fail('length');
        return Object.freeze({
          kind: 'duplicate',
          receipt: readReceipt(view, bytes, HEADER_BYTES),
        });
      }
      case TAG_REFUSED: {
        if (bytes.length !== HEADER_BYTES + REFUSAL_BYTES) return fail('length');
        const code = byteCode(PROCESSOR_REFUSALS, view.getUint8(8));
        const field = byteCode(COMMAND_FIELDS, view.getUint8(9));
        const storeCode = byteCode(STORE_CODES, view.getUint8(10));
        if (code == null || field === undefined || storeCode === undefined) return fail('code');
        if ((code === 'store-refused') !== (storeCode !== null)) return fail('code');
        if (view.getUint8(11) !== 0) return fail('reserved');
        const revision = getU53(view, 12);
        if (!isPositive(revision)) return fail('number');
        return Object.freeze({ kind: 'refused', code, field, storeCode, revision });
      }
      default:
        return fail('tag');
    }
  });
}

const sameBytes = (a: Uint8Array | null, b: Uint8Array | null): boolean => {
  if (a === null || b === null) return a === b;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
};

const sameFields = <T extends object>(a: T, b: T): boolean =>
  (Object.keys(a) as (keyof T)[]).every((k) => a[k] === b[k]) &&
  Object.keys(a).length === Object.keys(b).length;

/** Whether two write replies are equal in every field, segments byte by byte. */
export function writeReplyEquals(a: WriteReply, b: WriteReply): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case 'prepared': {
      const o = b as typeof a;
      return (
        sameFields(a.receipt, o.receipt) &&
        sameFields(a.change, o.change) &&
        sameBytes(a.selection, o.selection) &&
        sameBytes(a.record, o.record)
      );
    }
    case 'duplicate':
      return sameFields(a.receipt, (b as typeof a).receipt);
    case 'refused':
      return sameFields(a, b as typeof a);
  }
}

/**
 * The facts of a write reply for supervisor diagnostics: fixed codes, counts and segment sizes.
 * No request id, digest, revision, selection or record content: no identifier and no authored
 * data.
 */
export interface WriteReplyFacts {
  readonly kind: WriteReply['kind'];
  readonly command: CommandKind | null;
  readonly outcome: WriteOutcome | null;
  readonly history: HistoryEffect | null;
  readonly stepRefused: WriterStoreCode | null;
  readonly code: ProcessorRefusalCode | null;
  readonly storeCode: WriterStoreCode | null;
  readonly parts: number;
  readonly cells: number;
  readonly rows: number;
  readonly effects: number;
  readonly wholeWorkbook: boolean;
  readonly recordBytes: number;
  readonly selectionBytes: number;
}

export function writeReplyFacts(r: WriteReply): WriteReplyFacts {
  const none = {
    command: null,
    outcome: null,
    history: null,
    stepRefused: null,
    code: null,
    storeCode: null,
    parts: 0,
    cells: 0,
    rows: 0,
    effects: 0,
    wholeWorkbook: false,
    recordBytes: 0,
    selectionBytes: 0,
  };
  switch (r.kind) {
    case 'prepared':
      return Object.freeze({
        ...none,
        kind: r.kind,
        command: r.receipt.kind,
        outcome: r.receipt.outcome,
        history: r.change.history,
        stepRefused: r.change.stepRefused,
        parts: r.change.parts,
        cells: r.change.cells,
        rows: r.change.rows,
        effects: r.change.effects,
        wholeWorkbook: r.change.wholeWorkbook,
        recordBytes: r.record.length,
        selectionBytes: r.selection?.length ?? 0,
      });
    case 'duplicate':
      return Object.freeze({
        ...none,
        kind: r.kind,
        command: r.receipt.kind,
        outcome: r.receipt.outcome,
      });
    case 'refused':
      return Object.freeze({ ...none, kind: r.kind, code: r.code, storeCode: r.storeCode });
  }
}

// ---- Confirm ------------------------------------------------------------------------------------

/** 24 bytes: magic, version, 3 reserved, request id (U53), sequence (U53). */
export function encodeConfirmBody(b: ConfirmBody): Uint8Array | null {
  if (!isPositive(b?.requestId) || !isPositive(b.sequence)) return null;
  const out = new Uint8Array(CONFIRM_BODY_BYTES);
  const view = new DataView(out.buffer);
  writeHeader(view, MAGIC_CONFIRM_BODY, 0);
  putU53(view, 8, b.requestId);
  putU53(view, 16, b.sequence);
  return out;
}

export function decodeConfirmBody(bytes: Uint8Array): ConfirmBody | null {
  const out = decoding(() => {
    const view = header(bytes, MAGIC_CONFIRM_BODY);
    if (bytes.length !== CONFIRM_BODY_BYTES) return fail('length');
    if (view.getUint8(5) !== 0) return fail('reserved');
    const requestId = getU53(view, 8);
    const sequence = getU53(view, 16);
    if (!isPositive(requestId) || !isPositive(sequence)) return fail('number');
    return Object.freeze({ requestId, sequence });
  });
  return 'kind' in out ? null : out;
}

/**
 * Confirmed: header, request id, sequence, oldest retained sequence (0 for none), then the open
 * summary of `workbook/protocol.ts`. Refused: header, code (u8), 3 reserved, committed revision.
 * `null` when a number is out of range, the oldest sequence is above the confirmed one, or the
 * summary does not encode.
 */
export function encodeConfirmReply(r: ConfirmReply): Uint8Array | null {
  if (r?.kind === 'confirmed') {
    const oldest = r.oldestSequence;
    if (!isPositive(r.requestId) || !isPositive(r.sequence)) return null;
    if (oldest !== null && (!isPositive(oldest) || oldest > r.sequence)) return null;
    const summary = encodeOpenSummary(r.summary);
    if (summary === undefined) return null;
    const out = new Uint8Array(CONFIRM_REPLY_BYTES);
    const view = new DataView(out.buffer);
    writeHeader(view, MAGIC_CONFIRM_REPLY, TAG_CONFIRMED);
    putU53(view, 8, r.requestId);
    putU53(view, 16, r.sequence);
    putU53(view, 24, oldest ?? 0);
    out.set(summary, 32);
    return out;
  }
  if (r?.kind === 'refused') {
    const code = codeByte(CONFIRM_REFUSALS, r.code);
    if (code < 1 || !isPositive(r.revision)) return null;
    const out = new Uint8Array(CONFIRM_REFUSED_BYTES);
    const view = new DataView(out.buffer);
    writeHeader(view, MAGIC_CONFIRM_REPLY, TAG_CONFIRM_REFUSED);
    view.setUint8(8, code);
    putU53(view, 12, r.revision);
    return out;
  }
  return null;
}

export function decodeConfirmReply(bytes: Uint8Array): ConfirmReply | WireFault {
  return decoding(() => {
    const view = header(bytes, MAGIC_CONFIRM_REPLY);
    switch (view.getUint8(5)) {
      case TAG_CONFIRMED: {
        if (bytes.length !== CONFIRM_REPLY_BYTES) return fail('length');
        const requestId = getU53(view, 8);
        const sequence = getU53(view, 16);
        const oldest = getU53(view, 24);
        if (!isPositive(requestId) || !isPositive(sequence)) return fail('number');
        if (oldest < 0 || oldest > sequence) return fail('number');
        const summary = decodeOpenSummary(bytes.subarray(32));
        if (summary === undefined) return fail('summary');
        return Object.freeze({
          kind: 'confirmed',
          requestId,
          sequence,
          oldestSequence: oldest === 0 ? null : oldest,
          summary,
        });
      }
      case TAG_CONFIRM_REFUSED: {
        if (bytes.length !== CONFIRM_REFUSED_BYTES) return fail('length');
        const code = byteCode(CONFIRM_REFUSALS, view.getUint8(8));
        if (code == null) return fail('code');
        if (view.getUint8(9) !== 0 || view.getUint16(10) !== 0) return fail('reserved');
        const revision = getU53(view, 12);
        if (!isPositive(revision)) return fail('number');
        return Object.freeze({ kind: 'refused', code, revision });
      }
      default:
        return fail('tag');
    }
  });
}

/**
 * Whether a confirmed reply answers the confirm that the supervisor sent for the held write: the
 * same request id and sequence, and a summary at the receipt's revision.
 */
export function confirmAnswers(
  reply: ConfirmReply,
  sent: ConfirmBody,
  receipt: WireReceipt
): boolean {
  return (
    reply.kind === 'confirmed' &&
    reply.requestId === sent.requestId &&
    reply.sequence === sent.sequence &&
    receipt.requestId === sent.requestId &&
    reply.summary.revision === receipt.revision
  );
}
