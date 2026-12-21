/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The exact allowlist of the writer over typed input (server task 2.3; design section 2: "Allow
// only public user edits. Reject inverse operations, `setFullCalcOnLoad`, `dropCalcChain` and
// internal writes."). The command module validated the bytes. This copy applies the allowlist
// again on the typed objects, so no other op, value type or field reaches the store, and the store
// never keeps an object that the caller can still change:
//
// - an edit sets one cell (x:c, CT_Cell, ECMA-376 Part 1, 18.3.1.4), or clears
//   cell contents in a rectangle (ST_Ref, 18.18.62). Only setCellValue holds input.
// - a selection (`x:selection`, 18.3.1.78; its ranges an `ST_Sqref`, 18.18.76) is copied as a
//   core `HistorySelection` with 0-based integer cells, at most 64 ranges, as the store keeps;
// - each field is read once, so a value that is checked is the value that is used.
import { rangeBounds } from '@xlsx-editor.dev/core/store';
import type {
  CellInput,
  HistorySelection,
  RangeBox,
  WorkbookOp,
} from '@xlsx-editor.dev/core/store';
import type { WriterInput } from './types';

/** The most ranges of a selection that the history keeps (core `HISTORY_RANGES`). */
const MAX_SELECTION_RANGES = 64;

export interface CopiedEdit {
  readonly ops: readonly WorkbookOp[];
  readonly selectionBefore: HistorySelection | undefined;
  readonly selectionAfter: HistorySelection | undefined;
  /** The one sheet of every op, or undefined when they name several or none. */
  readonly sheet: string | undefined;
}

type Fault = 'malformed' | 'unsupported-operation' | 'too-many-ops';

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const isIndex = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** A copy of one value of the allowlist, or the fault of the value. */
function copyValue(raw: unknown): CellInput | Fault {
  if (!isRecord(raw)) return 'malformed';
  const type = raw.type;
  switch (type) {
    case 'number': {
      const value = raw.value;
      if (typeof value !== 'number' || !Number.isFinite(value)) return 'malformed';
      return Object.freeze({ type, value: value === 0 ? 0 : value });
    }
    case 'string': {
      const value = raw.value;
      return typeof value === 'string' ? Object.freeze({ type, value }) : 'malformed';
    }
    case 'boolean': {
      const value = raw.value;
      return typeof value === 'boolean' ? Object.freeze({ type, value }) : 'malformed';
    }
    case 'formula': {
      const text = raw.text;
      return typeof text === 'string' ? Object.freeze({ type, text }) : 'malformed';
    }
    case 'date': {
      const iso = raw.iso;
      return typeof iso === 'string' ? Object.freeze({ type, iso }) : 'malformed';
    }
    case 'empty':
      return Object.freeze({ type });
    default:
      return typeof type === 'string' ? 'unsupported-operation' : 'malformed';
  }
}

/** A copy of one op of the allowlist, or the fault of the op. */
type UserEdit = Extract<WorkbookOp, { op: 'setCellValue' | 'clearValues' }>;
function copyOp(raw: unknown): UserEdit | Fault {
  if (!isRecord(raw)) return 'malformed';
  const { op, sheet, ref } = raw;
  if (op !== 'setCellValue' && op !== 'clearValues')
    return typeof op === 'string' ? 'unsupported-operation' : 'malformed';
  if (typeof sheet !== 'string' || typeof ref !== 'string') return 'malformed';
  if (op === 'clearValues') {
    if (Object.hasOwn(raw, 'value') || ref.length > 21 || !rangeBounds(ref)) return 'malformed';
    return Object.freeze({ op, sheet, ref });
  }
  const copied = copyValue(raw.value);
  if (typeof copied === 'string') return copied;
  return Object.freeze({ op, sheet, ref, value: copied });
}

function copyCell(raw: unknown): { readonly row: number; readonly col: number } | undefined {
  if (!isRecord(raw)) return undefined;
  const { row, col } = raw;
  return isIndex(row) && isIndex(col) ? Object.freeze({ row, col }) : undefined;
}

function copyBox(raw: unknown): RangeBox | undefined {
  if (!Array.isArray(raw) || raw.length !== 4) return undefined;
  const [top, left, bottom, right] = raw as unknown[];
  if (!isIndex(top) || !isIndex(left) || !isIndex(bottom) || !isIndex(right)) return undefined;
  if (bottom < top || right < left) return undefined;
  return Object.freeze([top, left, bottom, right] as const);
}

/** A copy of a selection, `undefined` for none, or `malformed`. */
function copySelection(raw: unknown): HistorySelection | undefined | 'malformed' {
  if (raw === null || raw === undefined) return undefined;
  if (!isRecord(raw)) return 'malformed';
  const { sheet, range, active, anchor, focus, ranges, activeRange } = raw;
  const box = copyBox(range);
  const cells = [copyCell(active), copyCell(anchor), copyCell(focus)];
  if (typeof sheet !== 'string' || !box || cells.some((c) => !c)) return 'malformed';
  const [a, n, f] = cells as [
    HistorySelection['active'],
    HistorySelection['anchor'],
    HistorySelection['focus'],
  ];
  if (ranges === undefined && activeRange === undefined)
    return Object.freeze({ sheet, range: box, active: a, anchor: n, focus: f });
  // Two to 64 ranges with the position of the active one, or neither.
  if (!Array.isArray(ranges) || !isIndex(activeRange)) return 'malformed';
  const count = ranges.length;
  if (count < 2 || count > MAX_SELECTION_RANGES || activeRange >= count) return 'malformed';
  const boxes: RangeBox[] = [];
  for (let i = 0; i < count; i += 1) {
    const b = copyBox(ranges[i]);
    if (!b) return 'malformed';
    boxes.push(b);
  }
  return Object.freeze({
    sheet,
    range: box,
    active: a,
    anchor: n,
    focus: f,
    ranges: Object.freeze(boxes),
    activeRange,
  });
}

/** The allowed copy of an edit, or the fault of its first field outside the allowlist. */
export function copyEdit(
  input: Extract<WriterInput, { kind: 'edit' }>,
  maxOps: number
): CopiedEdit | Fault {
  const { ops, selectionBefore, selectionAfter } = input as unknown as Record<string, unknown>;
  if (!Array.isArray(ops)) return 'malformed';
  const count = ops.length;
  if (count > maxOps) return 'too-many-ops';
  const copied: WorkbookOp[] = [];
  let sheet: string | undefined;
  let mixed = false;
  for (let i = 0; i < count; i += 1) {
    const op = copyOp(ops[i]);
    if (typeof op === 'string') return op;
    const name = op.sheet;
    if (sheet === undefined && !mixed) sheet = name;
    else if (sheet !== name) ((mixed = true), (sheet = undefined));
    copied.push(op);
  }
  const before = copySelection(selectionBefore);
  const after = copySelection(selectionAfter);
  if (before === 'malformed' || after === 'malformed') return 'malformed';
  return { ops: Object.freeze(copied), selectionBefore: before, selectionAfter: after, sheet };
}
