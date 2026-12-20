/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The decoder of untrusted command bytes. Every byte is attacker-controlled.
 *
 * - The byte length is checked before any decode.
 * - UTF-8 is decoded strictly, and a byte order mark inside a string value stays (`ignoreBOM`).
 *   A byte order mark before the JSON text is refused: the canonical form never writes one.
 * - `JSON.parse` is not recursive in the engine. The validator then reads only known shapes at a
 *   fixed depth, counts each array before it reads it, and refuses any unknown or missing key.
 *   A `__proto__` key is an own key of the parsed object and an unknown key here.
 * - Strings must be well formed UTF-16. Text keeps its byte order mark, controls and a leading `=`.
 * - The decoder builds new frozen objects in the canonical key order. It never keeps the parsed
 *   object, so no input property reaches the store.
 *
 * The decoder reports a field from a fixed catalog and never echoes an input value.
 */
import {
  MAX_COLS,
  MAX_FORMULA_LENGTH,
  MAX_ROWS,
  MAX_STORED_SHEET_NAME,
  isIsoDate,
  parseCellRef,
  rangeBounds,
} from '@xlsx-editor.dev/core/store';
import type { RangeBox } from '@xlsx-editor.dev/core/store';
import { encodeCommand, recordOverheadBytes } from './encode';
import { DEFAULT_COMMAND_LIMITS, type CommandLimits } from './limits';
import { operationClass } from './operations';
import type {
  ClientCellValue,
  ClientCommand,
  ClientOp,
  ClientSelection,
  CommandEnvelope,
  CommandField,
  CommandRefusal,
  CommandRefusalCode,
  LogicalRevision,
  RequestId,
  SessionGeneration,
} from './types';

/** The protocol version of a client command and of its canonical form. */
export const COMMAND_PROTOCOL = 1;

/** The most UTF-16 code units of cell text. The store refuses longer text with `text-too-long`. */
export const MAX_CELL_TEXT = 32_767;

/** The most ranges that the history keeps with a selection (the store's own bound). */
export const MAX_SELECTION_RANGES = 64;

/** Strict UTF-8 that keeps a leading U+FEFF in the text, so a string value keeps it. */
const UTF8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

type Bag = Readonly<Record<string, unknown>>;

/** A refusal thrown inside the validator and caught at its entry. Never leaves this module. */
class Refused {
  constructor(
    readonly code: CommandRefusalCode,
    readonly field: CommandField
  ) {}
}

function fail(code: CommandRefusalCode, field: CommandField): never {
  throw new Refused(code, field);
}

function refusal(code: CommandRefusalCode, field: CommandField): CommandRefusal {
  return Object.freeze({ ok: false, code, field });
}

/** Parses strict UTF-8 JSON text. `undefined` when the bytes are not one JSON value. */
export function parseJsonBytes(bytes: Uint8Array): unknown {
  let text: string;
  try {
    text = UTF8.decode(bytes);
  } catch {
    return undefined;
  }
  // `JSON.parse` refuses a leading U+FEFF: it is not JSON white space.
  try {
    return JSON.parse(text) as unknown;
  } catch {
    return undefined;
  }
}

/**
 * An object with exactly the `required` keys and any of the `optional` keys. The value comes from
 * `JSON.parse`, so it is a plain object and every key is an own data property.
 */
export function exactObject(
  value: unknown,
  required: readonly string[],
  optional: readonly string[] = []
): Bag | undefined {
  // An array has index keys and no required key, so it never passes.
  if (typeof value !== 'object' || value === null) return undefined;
  const keys = Object.keys(value);
  for (const key of keys) {
    if (!required.includes(key) && !optional.includes(key)) return undefined;
  }
  for (const key of required) {
    if (!Object.prototype.hasOwnProperty.call(value, key)) return undefined;
  }
  return value as Bag;
}

function has(bag: Bag, key: string): boolean {
  return Object.prototype.hasOwnProperty.call(bag, key);
}

/** Whether every surrogate in `text` is part of a pair, so UTF-8 encodes it without loss. */
export function wellFormed(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const unit = text.charCodeAt(i);
    if (unit < 0xd800 || unit > 0xdfff) continue;
    if (unit > 0xdbff) return false;
    const next = i + 1 < text.length ? text.charCodeAt(i + 1) : 0;
    if (next < 0xdc00 || next > 0xdfff) return false;
    i += 1;
  }
  return true;
}

function text(value: unknown, min: number, max: number, field: CommandField): string {
  if (typeof value !== 'string') return fail('malformed', field);
  if (value.length > max) return fail(field === 'value' ? 'too-large' : 'malformed', field);
  if (value.length < min || !wellFormed(value)) return fail('malformed', field);
  return value;
}

/** A positive safe integer. */
export function positive(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 1;
}

function index(value: unknown, limit: number): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value >= limit)
    return fail('malformed', 'selection');
  return value;
}

function sheetName(value: unknown, field: CommandField): string {
  return text(value, 1, MAX_STORED_SHEET_NAME, field);
}

function cellValue(input: unknown): ClientCellValue {
  if (typeof input !== 'object' || input === null || Array.isArray(input))
    return fail('malformed', 'value');
  const type = (input as Bag).type;
  switch (type) {
    case 'number': {
      const bag = exactObject(input, ['type', 'value']) ?? fail('malformed', 'value');
      const n = bag.value;
      if (typeof n !== 'number' || !Number.isFinite(n)) return fail('malformed', 'value');
      // `-0` and `0` are one cell value, and the canonical text of both is `0`.
      return Object.freeze({ type, value: n === 0 ? 0 : n });
    }
    case 'string': {
      const bag = exactObject(input, ['type', 'value']) ?? fail('malformed', 'value');
      return Object.freeze({ type, value: text(bag.value, 0, MAX_CELL_TEXT, 'value') });
    }
    case 'boolean': {
      const bag = exactObject(input, ['type', 'value']) ?? fail('malformed', 'value');
      if (typeof bag.value !== 'boolean') return fail('malformed', 'value');
      return Object.freeze({ type, value: bag.value });
    }
    case 'formula': {
      const bag = exactObject(input, ['type', 'text']) ?? fail('malformed', 'value');
      return Object.freeze({ type, text: text(bag.text, 1, MAX_FORMULA_LENGTH, 'value') });
    }
    case 'date': {
      const bag = exactObject(input, ['type', 'iso']) ?? fail('malformed', 'value');
      const iso = bag.iso;
      if (typeof iso !== 'string' || !isIsoDate(iso)) return fail('malformed', 'value');
      return Object.freeze({ type, iso });
    }
    case 'empty': {
      exactObject(input, ['type']) ?? fail('malformed', 'value');
      return Object.freeze({ type });
    }
    default:
      return fail('malformed', 'value');
  }
}

/**
 * One cell in canonical A1 form (`ST_CellRef`, ECMA-376 Part 1, 18.18.7), inside the grid. The core
 * reader takes only that form: uppercase letters, no `$`, no leading zero, and it checks the length
 * first.
 */
function cellRef(value: unknown): string {
  if (typeof value !== 'string' || parseCellRef(value) === null) return fail('malformed', 'ref');
  return value;
}

function operation(input: unknown): ClientOp {
  if (typeof input !== 'object' || input === null || Array.isArray(input))
    return fail('malformed', 'op');
  const name = (input as Bag).op;
  if (typeof name !== 'string') return fail('malformed', 'op');
  // The class decides before the shape, so an internal operation gets its precise code.
  const kind = operationClass(name);
  if (kind === 'internal') return fail('internal-operation', 'op');
  if (kind === 'unsupported') return fail('unsupported-operation', 'op');
  if (kind !== 'accept') return fail('malformed', 'op');
  if (name === 'clearValues') {
    // At most two ST_CellRef endpoints (XFD1048576) and a colon. Reject oversized
    // text before splitting the ST_Ref (ECMA-376 Part 1, 18.18.7 and 18.18.62).
    const bag = exactObject(input, ['op', 'sheet', 'ref']) ?? fail('malformed', 'op');
    const ref = bag.ref;
    if (typeof ref !== 'string' || ref.length > 21 || !rangeBounds(ref))
      return fail('malformed', 'ref');
    return Object.freeze({ op: name, sheet: sheetName(bag.sheet, 'sheet'), ref });
  }
  const bag = exactObject(input, ['op', 'sheet', 'ref', 'value']) ?? fail('malformed', 'op');
  return Object.freeze({
    op: 'setCellValue',
    sheet: sheetName(bag.sheet, 'sheet'),
    ref: cellRef(bag.ref),
    value: cellValue(bag.value),
  });
}

function cell(value: unknown): { readonly row: number; readonly col: number } {
  const bag = exactObject(value, ['row', 'col']) ?? fail('malformed', 'selection');
  return Object.freeze({ row: index(bag.row, MAX_ROWS), col: index(bag.col, MAX_COLS) });
}

function box(value: unknown): RangeBox {
  if (!Array.isArray(value) || value.length !== 4) return fail('malformed', 'selection');
  const top = index(value[0], MAX_ROWS);
  const left = index(value[1], MAX_COLS);
  const bottom = index(value[2], MAX_ROWS);
  const right = index(value[3], MAX_COLS);
  if (top > bottom || left > right) return fail('malformed', 'selection');
  return Object.freeze([top, left, bottom, right] as const);
}

function sameBox(a: RangeBox, b: RangeBox): boolean {
  return a[0] === b[0] && a[1] === b[1] && a[2] === b[2] && a[3] === b[3];
}

/**
 * A selection in the form that the history keeps without a change: the active cell inside the
 * active range, and either one range, or 2 to 64 ranges with the index of the active one.
 */
function selection(value: unknown, persisted: boolean): ClientSelection | null {
  if (value === null && persisted) return null;
  const bag =
    exactObject(
      value,
      ['sheet', 'active', 'anchor', 'focus', 'range'],
      ['ranges', 'activeRange']
    ) ?? fail('malformed', 'selection');
  const sheet = sheetName(bag.sheet, 'selection');
  const active = cell(bag.active);
  const anchor = cell(bag.anchor);
  const focus = cell(bag.focus);
  const range = box(bag.range);
  if (
    active.row < range[0] ||
    active.row > range[2] ||
    active.col < range[1] ||
    active.col > range[3]
  )
    return fail('malformed', 'selection');
  if (has(bag, 'ranges') !== has(bag, 'activeRange')) return fail('malformed', 'selection');
  if (!has(bag, 'ranges')) return Object.freeze({ sheet, active, anchor, focus, range });
  const list = bag.ranges;
  if (!Array.isArray(list)) return fail('malformed', 'selection');
  if (list.length > MAX_SELECTION_RANGES) return fail('too-many-ranges', 'selection');
  if (list.length < 2) return fail('malformed', 'selection');
  const ranges: RangeBox[] = [];
  for (let i = 0; i < list.length; i += 1) ranges.push(box(list[i]));
  const activeRange = index(bag.activeRange, ranges.length);
  if (!sameBox(ranges[activeRange]!, range)) return fail('malformed', 'selection');
  return Object.freeze({
    sheet,
    active,
    anchor,
    focus,
    range,
    ranges: Object.freeze(ranges),
    activeRange,
  });
}

const EDIT_KEYS = ['kind', 'baseRevision', 'ops'] as const;
const HISTORY_KEYS = ['kind', 'baseRevision'] as const;
const SELECTION_KEYS = ['selectionBefore', 'selectionAfter'] as const;

/**
 * Reads the command part. `extra` are the envelope keys around it. On input the two selections are
 * optional. In a persisted record both are present and can be `null`.
 */
function command(
  input: unknown,
  extra: readonly string[],
  persisted: boolean,
  limits: CommandLimits
): { readonly bag: Bag; readonly command: ClientCommand } {
  if (typeof input !== 'object' || input === null || Array.isArray(input))
    return fail('malformed', 'body');
  const kind = (input as Bag).kind;
  if (kind === 'undo' || kind === 'redo') {
    const bag = exactObject(input, [...extra, ...HISTORY_KEYS]) ?? fail('malformed', 'body');
    if (!positive(bag.baseRevision)) return fail('malformed', 'baseRevision');
    return {
      bag,
      command: Object.freeze({ kind, baseRevision: bag.baseRevision as LogicalRevision }),
    };
  }
  if (kind !== 'edit') return fail('malformed', 'kind');
  const bag =
    (persisted
      ? exactObject(input, [...extra, ...EDIT_KEYS, ...SELECTION_KEYS])
      : exactObject(input, [...extra, ...EDIT_KEYS], SELECTION_KEYS)) ?? fail('malformed', 'body');
  if (!positive(bag.baseRevision)) return fail('malformed', 'baseRevision');
  const list = bag.ops;
  if (!Array.isArray(list)) return fail('malformed', 'ops');
  if (list.length > limits.maxOps) return fail('too-large', 'ops');
  if (list.length === 0) return fail('malformed', 'ops');
  const ops: ClientOp[] = [];
  for (let i = 0; i < list.length; i += 1) {
    const op = operation(list[i]);
    if (ops.length > 0 && op.sheet !== ops[0]!.sheet) return fail('mixed-sheets', 'sheet');
    ops.push(op);
  }
  const before = has(bag, 'selectionBefore') ? selection(bag.selectionBefore, persisted) : null;
  const after = has(bag, 'selectionAfter') ? selection(bag.selectionAfter, persisted) : null;
  return {
    bag,
    command: Object.freeze({
      kind,
      baseRevision: bag.baseRevision as LogicalRevision,
      ops: Object.freeze(ops),
      selectionBefore: before,
      selectionAfter: after,
    }),
  };
}

/** An opaque generation: 1 to `maxGenerationLength` visible ASCII characters. */
function generation(value: unknown, limits: CommandLimits): SessionGeneration {
  if (typeof value !== 'string' || value.length < 1 || value.length > limits.maxGenerationLength)
    return fail('malformed', 'generation');
  for (let i = 0; i < value.length; i += 1) {
    const unit = value.charCodeAt(i);
    if (unit < 0x21 || unit > 0x7e) return fail('malformed', 'generation');
  }
  return value as SessionGeneration;
}

/** Whether a generation from the access session has the form that the decoder accepts. */
export function isSessionGeneration(
  value: unknown,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): value is SessionGeneration {
  try {
    generation(value, limits);
    return true;
  } catch (error) {
    if (error instanceof Refused) return false;
    throw error;
  }
}

/**
 * Decodes one client command from untrusted bytes. The envelope holds the canonical bytes of the
 * command. A command whose record cannot fit one journal frame is refused here, before any digest.
 */
export function decodeCommand(
  bytes: Uint8Array,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): { readonly ok: true; readonly envelope: CommandEnvelope } | CommandRefusal {
  if (!(bytes instanceof Uint8Array)) return refusal('malformed', 'body');
  if (bytes.byteLength > limits.maxInputBytes) return refusal('too-large', 'body');
  const value = parseJsonBytes(bytes);
  if (value === undefined) return refusal('malformed', 'body');
  // The protocol decides the shape, so it is read first.
  if (typeof value !== 'object' || value === null || Array.isArray(value))
    return refusal('malformed', 'body');
  if ((value as Bag).protocol !== COMMAND_PROTOCOL) return refusal('malformed', 'protocol');
  try {
    const read = command(value, ['protocol', 'generation', 'requestId'], false, limits);
    const gen = generation(read.bag.generation, limits);
    if (!positive(read.bag.requestId)) return refusal('malformed', 'requestId');
    const canonical = encodeCommand(read.command);
    if (canonical.byteLength + recordOverheadBytes() > limits.maxRecordBytes)
      return refusal('too-large', 'body');
    return {
      ok: true,
      envelope: Object.freeze({
        generation: gen,
        requestId: read.bag.requestId as RequestId,
        command: read.command,
        canonical,
      }),
    };
  } catch (error) {
    if (error instanceof Refused) return refusal(error.code, error.field);
    throw error;
  }
}

/**
 * Reads the command part of a persisted record: the canonical form, with `protocol` and both
 * selections present. `undefined` when it is not a valid command.
 */
export function readPersistedCommand(
  value: unknown,
  limits: CommandLimits = DEFAULT_COMMAND_LIMITS
): ClientCommand | undefined {
  try {
    const read = command(value, ['protocol'], true, limits);
    if (read.bag.protocol !== COMMAND_PROTOCOL) return undefined;
    return read.command;
  } catch (error) {
    if (error instanceof Refused) return undefined;
    throw error;
  }
}
