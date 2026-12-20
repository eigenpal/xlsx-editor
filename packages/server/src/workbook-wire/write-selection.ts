/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The selection segment of a prepared write reply (`write.ts`): the history selection after the
 * command, which the client restores after the confirm. It holds a sheet name, which is authored
 * text, so the supervisor never decodes it: it checks only its length and passes an owned copy
 * on. The worker encodes it, and the client side decodes it.
 *
 * The shape is the one that the history keeps (`HistorySelection`), with the same checks as the
 * command decoder: the active cell inside the active range, and either one range, or 2 to
 * `MAX_SELECTION_RANGES` ranges with the position of the active one. A selection names cells as
 * an `x:selection` element does (ECMA-376 Part 1, 18.3.1.78; `ST_Sqref`, 18.18.76).
 *
 * Layout, big endian as in `workbook/protocol.ts`: name byte length (u32), the name as UTF-8,
 * active, anchor and focus (row, col: u32 each), range (top, left, bottom, right: u32 each),
 * range count (u8: 0, or 2 to 64), active range (u8), 2 reserved bytes (0), then each range.
 */
import {
  MAX_COLS,
  MAX_ROWS,
  MAX_STORED_SHEET_NAME,
  type HistorySelection,
  type RangeBox,
} from '@xlsx-editor.dev/core/store';
import { MAX_SELECTION_RANGES, wellFormed } from '../workbook-command/decode';

const FIXED_BYTES = 4 + 3 * 8 + 16 + 4;
const BOX_BYTES = 16;
/** UTF-8 writes at most 3 bytes for each UTF-16 code unit. */
const MAX_NAME_BYTES = 3 * MAX_STORED_SHEET_NAME;

/** The most bytes of one selection segment. */
export const WRITE_SELECTION_MAX_BYTES =
  FIXED_BYTES + MAX_NAME_BYTES + MAX_SELECTION_RANGES * BOX_BYTES;

const UTF8_ENCODE = new TextEncoder();
const UTF8_DECODE = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

const isRow = (v: unknown): v is number =>
  Number.isInteger(v) && (v as number) >= 0 && (v as number) < MAX_ROWS;
const isCol = (v: unknown): v is number =>
  Number.isInteger(v) && (v as number) >= 0 && (v as number) < MAX_COLS;

function isCell(c: unknown): c is { readonly row: number; readonly col: number } {
  if (typeof c !== 'object' || c === null) return false;
  const v = c as { row?: unknown; col?: unknown };
  return isRow(v.row) && isCol(v.col);
}

function isBox(b: unknown): b is RangeBox {
  if (!Array.isArray(b) || b.length !== 4) return false;
  const [top, left, bottom, right] = b as unknown[];
  return (
    isRow(top) && isCol(left) && isRow(bottom) && isCol(right) && top <= bottom && left <= right
  );
}

const sameBox = (a: RangeBox, b: RangeBox) =>
  a[0] === b[0] && a[1] === b[1] && a[2] === b[2] && a[3] === b[3];

const inside = (c: { row: number; col: number }, b: RangeBox) =>
  c.row >= b[0] && c.row <= b[2] && c.col >= b[1] && c.col <= b[3];

/** Whether `s` is a selection that the history keeps, checked as the command decoder does. */
export function isWireSelection(s: unknown): s is HistorySelection {
  if (typeof s !== 'object' || s === null) return false;
  const v = s as Partial<Record<keyof HistorySelection, unknown>>;
  if (
    typeof v.sheet !== 'string' ||
    v.sheet.length < 1 ||
    v.sheet.length > MAX_STORED_SHEET_NAME ||
    !wellFormed(v.sheet) ||
    !isCell(v.active) ||
    !isCell(v.anchor) ||
    !isCell(v.focus) ||
    !isBox(v.range) ||
    !inside(v.active, v.range)
  )
    return false;
  if ((v.ranges === undefined) !== (v.activeRange === undefined)) return false;
  if (v.ranges === undefined) return true;
  const list = v.ranges;
  if (!Array.isArray(list) || list.length < 2 || list.length > MAX_SELECTION_RANGES) return false;
  if (!list.every(isBox)) return false;
  const at = v.activeRange;
  return (
    Number.isInteger(at) &&
    (at as number) >= 0 &&
    (at as number) < list.length &&
    sameBox(list[at as number] as RangeBox, v.range)
  );
}

/** The segment of a selection, or `null` when it is not a selection that the history keeps. */
export function encodeWriteSelection(s: HistorySelection): Uint8Array | null {
  if (!isWireSelection(s)) return null;
  const name = UTF8_ENCODE.encode(s.sheet);
  const ranges = s.ranges ?? [];
  const out = new Uint8Array(FIXED_BYTES + name.length + ranges.length * BOX_BYTES);
  const view = new DataView(out.buffer);
  view.setUint32(0, name.length);
  out.set(name, 4);
  let at = 4 + name.length;
  const put = (n: number) => {
    view.setUint32(at, n);
    at += 4;
  };
  for (const c of [s.active, s.anchor, s.focus]) {
    put(c.row);
    put(c.col);
  }
  for (const n of s.range) put(n);
  view.setUint8(at, ranges.length);
  view.setUint8(at + 1, s.activeRange ?? 0);
  view.setUint16(at + 2, 0);
  at += 4;
  for (const r of ranges) for (const n of r) put(n);
  return out;
}

/**
 * The selection of a segment, or `null` for bytes that are not exactly one valid segment. The
 * result is a frozen copy: it keeps no reference to `bytes`.
 */
export function decodeWriteSelection(bytes: Uint8Array): HistorySelection | null {
  if (!(bytes instanceof Uint8Array)) return null;
  if (bytes.length < FIXED_BYTES || bytes.length > WRITE_SELECTION_MAX_BYTES) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const nameBytes = view.getUint32(0);
  if (nameBytes < 1 || nameBytes > MAX_NAME_BYTES || FIXED_BYTES + nameBytes > bytes.length)
    return null;
  let sheet: string;
  try {
    sheet = UTF8_DECODE.decode(bytes.subarray(4, 4 + nameBytes));
  } catch {
    return null;
  }
  let at = 4 + nameBytes;
  const get = () => {
    const n = view.getUint32(at);
    at += 4;
    return n;
  };
  const cell = () => Object.freeze({ row: get(), col: get() });
  const box = () => Object.freeze([get(), get(), get(), get()] as const);
  const active = cell();
  const anchor = cell();
  const focus = cell();
  const range = box();
  const count = view.getUint8(at);
  const activeRange = view.getUint8(at + 1);
  if (view.getUint16(at + 2) !== 0) return null;
  at += 4;
  if (bytes.length !== at + count * BOX_BYTES) return null;
  if (count === 0 && activeRange !== 0) return null;
  const ranges: RangeBox[] = [];
  for (let i = 0; i < count; i += 1) ranges.push(box());
  const s: HistorySelection =
    count === 0
      ? { sheet, active, anchor, focus, range }
      : { sheet, active, anchor, focus, range, ranges: Object.freeze(ranges), activeRange };
  return isWireSelection(s) ? Object.freeze(s) : null;
}
