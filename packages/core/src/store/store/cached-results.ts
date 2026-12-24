// The cached results of a save copy (server task 2.4, design section 5 of the change
// `server-workbook-calculation`): one internal typed write that puts verified formula results in
// `x:v` and records the calculation state in the flags, on a disposable save-copy store
// (`createSaveCopyStore`). It is not a `WorkbookOp`: a client batch cannot name it, and
// `transact` refuses an object of its shape that `cachedResultsWrite` did not make, and the
// write on any store but a save copy. It is a derived cache write, not an input edit, so it sets
// no stale flag and drops no calculation chain (`calc.ts`), and it enters no history.
//
// - Cell (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4): a result goes in `x:v` (`ST_Xstring`,
//   18.3.1.96; 22.9.2.19), escaped with `encodeXstring`, after the `x:f` of the cell, with
//   `@t` (`ST_CellType`, 18.18.11) `str` for text, `b` for a logical (`1` or `0`), `e` for an
//   error, and no `@t` for a number (the schema default `n`). A date is a number: a serial. The
//   formula, the cell format, `@cm`, `x:extLst`, and every other attribute stay.
// - Error (18.17.3): one of the error values that the subclause lists.
// - Identity: the write names the formula that the result belongs to, by its `x:f/@t`
//   (`ST_CellFormulaType`, 18.18.6) and its text (`CT_CellFormula`, 18.3.1.40), decoded as an
//   `ST_Xstring` (22.9.2.19). A shared child ignores its own text: the master overrides, and the
//   identity is the decoded master text moved by the offset of the child. The child must be in
//   the range (`@ref`, `ST_Ref`, 18.18.62) of the one master of its group, read as an A1
//   reference (18.17.2.3.1) the way the server sheet reader reads it: `$` markers, column
//   letters in either case, leading zeros in a row, whole columns or rows, and ends in either
//   order. A group whose master range does not read so has no single master, and every child
//   is refused with `shared-formula`. Master ranges of one sheet shall not overlap (18.3.1.40):
//   a sheet where two do has no single master for any group, so every shared cell of it is
//   refused. The check sorts the masters and reads a column index, never each pair of masters
//   or each cell of a range. Group indexes (`@si`,
//   `xsd:unsignedInt`) compare as numbers, so `007` names group 7. A cell whose formula differs
//   is refused with `stale-revision`: the result belongs to another revision.
// - Ownership: only a cell with one direct `x:f` takes a result. A cell inside the range of an
//   array formula holds no `x:f`, so its cached value stays. A data table formula, a formula
//   inside `mc:AlternateContent`, a cell with `x:is`, `@vm`, or a child out of place, and a
//   formula whose text cannot be read are refused. An `x:f` with an element child has no single
//   text, and a result would drop an element child of `x:v`: a reader can ignore or unwrap such
//   a child (ECMA-376 Part 3, 7.2, 7.3 and 9.2 to 9.4). Both are refused with
//   `cell-alternate-content`, so the cell keeps its markup and stays unresolved. A protected
//   sheet takes the write: it changes no input.
// - Unresolved: a cell with a null result keeps its previous cache, or none. Nothing is made up.
//   A sheet that is not current takes results for any of its formula cells, also a value that an
//   earlier calculation derived for the same formula, and keeps the other caches as they are.
// - Sheet (`x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79): `current` clears `@fullCalcOnLoad`
//   and is proven first. Every formula cell of the sheet must hold one direct `x:f` with a result
//   in the write, no array formula may cover more than its own cell, and the part may hold no
//   other `x:f`: one wrapped in markup compatibility content, or in an element that a reader can
//   unwrap, is a formula that the write cannot see. Otherwise the write is refused. A sheet that
//   is not current gets `@fullCalcOnLoad="1"`, with a new `x:sheetCalcPr` after `x:sheetData`
//   (`CT_Worksheet`). A sheet that the write does not name keeps its flag. A named sheet whose
//   `x:sheetCalcPr` is inside markup compatibility content, or repeated, is refused with
//   `invalid-part`: the write cannot tell which property a reader reads (Part 3, 7.3 and 9.2).
// - Workbook (`x:calcPr`, `CT_CalcPr`, 18.2.2): `workbookCurrent` needs every sheet that can hold
//   a formula, also a sheet kept as bytes, to be named and current. It then clears
//   `@fullCalcOnLoad` and sets a stored `@calcCompleted="0"` to `1` (default true). Otherwise it
//   sets `@fullCalcOnLoad="1"` and `@calcCompleted="0"`. Every other setting stays. A sheet
//   counts as one that can hold a formula when a cell holds an `x:f` inside an element that a
//   reader can unwrap (`partHasFormula`), so such a sheet is never left out. An `x:calcPr` inside
//   markup compatibility content, or repeated, refuses the write with `invalid-part`.
// - Calculation chain (18.6): unchanged. The live store already drops it for formula edits.
//
// The write reads one workbook index of the pinned package, and each named worksheet from its
// pinned part: the cells that it names, the cells of a shared group when it names a shared
// formula, and for a current sheet the cells and the elements of the part. It never iterates the
// grid, and it builds the output package once. A refusal leaves the package unchanged.

import type { Element, Node, XmlPart } from '../package/tree.ts';
import { relationshipsOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child } from '../package/query.ts';
import { columnNumber, formatCellRef, MAX_COLS, MAX_ROWS, parseCellRef } from '../cell-ref.ts';
import { moveFormula } from '../formula/format.ts';
import type { RowEdit } from '../workbook/row-delta.ts';
import { sharedIndexKey, sharedKeyOf } from '../workbook/shared-index.ts';
import { cellKey, sheetIndex, type CellEntry, type SheetIndex } from '../workbook/sheet-index.ts';
import {
  sheetByName,
  sheetNameKey,
  workbookIndex,
  type SheetEntry,
  type WorkbookIndex,
} from '../workbook/workbook-index.ts';
import { decodeXstring, encodeXstring } from '../workbook/xstring.ts';
import {
  propertyPlaces,
  sameNode,
  sheetPartMayHoldFormula,
  withFullCalcOnLoadPart,
} from './calc.ts';
import { withSheetData } from './cells.ts';
import { IdSource, smlElement, textNode, withAttr, withChild } from './tree-edit.ts';
import { MAX_CELL_TEXT, type OpRejection } from './ops.ts';

/** An error from ECMA-376 Part 1, 18.17.3 or a missing field in a calculated value. */
export type CachedError =
  | '#DIV/0!'
  | '#GETTING_DATA'
  | '#N/A'
  | '#NAME?'
  | '#NULL!'
  | '#NUM!'
  | '#REF!'
  | '#VALUE!'
  | '#FIELD!';

const CACHED_ERRORS: ReadonlySet<string> = new Set<CachedError>([
  '#DIV/0!',
  '#GETTING_DATA',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
  // The missing field extension has a text error cache (18.3.1.96,
  // x:v, ST_Xstring) and x:c/@t="e" (18.3.1.4, CT_Cell, 18.18.11).
  '#FIELD!',
]);

/**
 * A verified formula result for `x:v`: a finite number (a date as its serial), a text, a logical,
 * or an error value.
 */
export type CachedResult =
  | { readonly type: 'number'; readonly value: number }
  | { readonly type: 'string'; readonly value: string }
  | { readonly type: 'boolean'; readonly value: boolean }
  | { readonly type: 'error'; readonly value: CachedError };

/** The formula types (`x:f/@t`, `ST_CellFormulaType`) whose cell takes a result. */
export type CachedFormulaType = 'normal' | 'shared' | 'array';

/** One formula cell of a save copy and its result. */
export interface CachedCell {
  /** The cell in A1 notation, such as `B4`. */
  readonly ref: string;
  /**
   * The formula that the result belongs to: its `x:f/@t` (`normal` when absent) and its text
   * without `=`, decoded, as the evaluator read it. A shared child has its master's text moved.
   */
  readonly formula: { readonly type: CachedFormulaType; readonly text: string };
  /** The verified result, or null when it is unresolved: the cell keeps its previous cache. */
  readonly result: CachedResult | null;
}

/** The results of one worksheet. */
export interface CachedSheet {
  /** The sheet name. */
  readonly sheet: string;
  /** Every formula of the sheet is current: the write clears its flag after it checks this. */
  readonly current: boolean;
  readonly cells: readonly CachedCell[];
}

/** The results of one save copy. */
export interface CachedResults {
  readonly sheets: readonly CachedSheet[];
  /** Every formula of the workbook is current: the write records completed calculation. */
  readonly workbookCurrent: boolean;
}

/** The name of the internal write, which no `WorkbookOp` has. */
export const CACHED_RESULTS_OP = 'writeCachedResults';

/**
 * The internal typed write of {@link CachedResults}, made only by {@link cachedResultsWrite}. Pass
 * it alone to `transact` on a store of `createSaveCopyStore`.
 */
export interface CachedResultsWrite {
  readonly op: typeof CACHED_RESULTS_OP;
  readonly results: CachedResults;
}

/** The writes that `cachedResultsWrite` made. A copy of one of them is not in it. */
const MADE = new WeakSet<object>();

/** A frozen copy of the typed fields of a result, so the caller cannot change it after a check. */
function resultCopy(r: CachedResult | null): CachedResult | null {
  if (r === null) return null;
  return Object.freeze({ type: r.type, value: r.value } as CachedResult);
}

/**
 * The internal write of `results`, as a frozen copy of their typed fields. It checks nothing:
 * `transact` checks the write against the save copy.
 */
export function cachedResultsWrite(results: CachedResults): CachedResultsWrite {
  const sheets = Array.from(results.sheets, (s) =>
    Object.freeze({
      sheet: s.sheet,
      current: s.current,
      cells: Object.freeze(
        Array.from(s.cells, (c) =>
          Object.freeze({
            ref: c.ref,
            formula: Object.freeze({ type: c.formula?.type, text: c.formula?.text }),
            result: resultCopy(c.result),
          })
        )
      ),
    })
  );
  const write = Object.freeze({
    op: CACHED_RESULTS_OP,
    results: Object.freeze({
      sheets: Object.freeze(sheets),
      workbookCurrent: results.workbookCurrent,
    }),
  }) as CachedResultsWrite;
  MADE.add(write);
  return write;
}

/** Whether an op names the internal write, made by `cachedResultsWrite` or not. */
export const namesCachedResults = (op: unknown): boolean =>
  typeof op === 'object' && op !== null && (op as { op?: unknown }).op === CACHED_RESULTS_OP;

/** Whether `cachedResultsWrite` made this write. */
export const madeCachedResults = (op: unknown): op is CachedResultsWrite =>
  typeof op === 'object' && op !== null && MADE.has(op);

type Refusal = { readonly ok: false; readonly rejection: OpRejection };
const refusal = (code: OpRejection['code'], detail: string, subject?: string): Refusal => ({
  ok: false,
  rejection: { code, detail, ...(subject !== undefined ? { subject } : {}) },
});

/** The text of `x:v` for a result, or a refusal. */
function valueText(r: CachedResult, at: string): { t: string | undefined; v: string } | Refusal {
  switch (r.type) {
    case 'number':
      if (typeof r.value !== 'number' || !Number.isFinite(r.value))
        return refusal('bad-value', 'a number result is finite', at);
      // `-0` reads back as 0.
      return { t: undefined, v: String(r.value === 0 ? 0 : r.value) };
    case 'string':
      if (typeof r.value !== 'string') return refusal('bad-value', 'a text result is text', at);
      if (r.value.length > MAX_CELL_TEXT)
        return refusal(
          'text-too-long',
          `a text result holds at most ${MAX_CELL_TEXT} characters`,
          at
        );
      return { t: 'str', v: encodeXstring(r.value) };
    case 'boolean':
      if (typeof r.value !== 'boolean')
        return refusal('bad-value', 'a logical result is true or false', at);
      return { t: 'b', v: r.value ? '1' : '0' };
    case 'error':
      if (!CACHED_ERRORS.has(r.value as string))
        return refusal('bad-value', 'an error result is an error value of 18.17.3', at);
      return { t: 'e', v: r.value };
    default:
      return refusal('bad-value', 'a result is a number, a text, a logical, or an error', at);
  }
}

const isX = (n: Node, local: string): n is Element =>
  n.type === 'element' && n.ns === NS.x && n.local === local;

/**
 * The text of an element whose children are text only, or undefined when it has an element
 * child. A reader that applies ECMA-376 Part 3, 9.2 to 9.4 can ignore that child or unwrap it,
 * so the element has no single text (`x:f`), and a write that replaces its children drops
 * content (`x:v`).
 */
function plainText(el: Element): string | undefined {
  let out = '';
  for (const n of el.children) {
    if (n.type !== 'text') return undefined;
    out += n.value;
  }
  return out;
}

/**
 * Why a cell cannot take a result, or undefined: its children are one direct `x:f`, at most one
 * `x:v`, and at most one `x:extLst`, it has no `@vm`, and its formula is of a type that takes one.
 */
function cellBlocker(el: Element, at: string): Refusal | undefined {
  let f = 0;
  let v = 0;
  let ext = 0;
  for (const n of el.children) {
    if (n.type !== 'element') continue;
    if (n.ns !== NS.x)
      return refusal('cell-alternate-content', 'the cell holds content of another namespace', at);
    if (n.local === 'f') f += 1;
    else if (n.local === 'v') v += 1;
    else if (n.local === 'extLst') ext += 1;
    else return refusal('bad-reference', `the cell holds x:${n.local}, which takes no result`, at);
  }
  if (f !== 1 || v > 1 || ext > 1)
    return refusal('bad-reference', 'the cell holds no single formula that takes a result', at);
  if (attr(el, 'vm') !== undefined)
    return refusal('bad-reference', 'the cell has value metadata (@vm)', at);
  return undefined;
}

/** The type of a direct `x:f`, `normal` when `@t` is absent. */
const formulaType = (f: Element): string => attr(f, 't') ?? 'normal';

/** A cell range of `ST_Ref` (18.18.62): 0-based and inclusive. */
interface Area {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

const isLetter = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);

/**
 * One end of an `@ref` in the A1 style (18.17.2.3.1): an optional `$` and column letters, which
 * are not case-sensitive, then an optional `$` and a row digit sequence that is not zero. Either
 * part can be absent, not both. The same rules as `refEnd` of the server sheet reader. It reads
 * each code unit once; `parseCellRef` stays the reader of `x:c/@r`, which holds no `$`.
 */
function refEnd(text: string): { row?: number; col?: number } | undefined {
  let i = text.charCodeAt(0) === 36 ? 1 : 0;
  const lettersStart = i;
  while (i < text.length && isLetter(text.charCodeAt(i))) i += 1;
  const letters = text.slice(lettersStart, i);
  if (letters.length > 3) return undefined;
  // A `$` before the row. With no letters, a first `$` (`$1`) was the `$` of the row.
  if (letters.length > 0 && text.charCodeAt(i) === 36) {
    i += 1;
    if (i === text.length) return undefined;
  }
  let row: number | undefined;
  if (i < text.length) {
    row = 0;
    for (; i < text.length; i += 1) {
      const c = text.charCodeAt(i);
      if (c < 48 || c > 57) return undefined;
      row = row * 10 + (c - 48);
      if (row > MAX_ROWS) return undefined;
    }
    if (row < 1) return undefined;
  }
  const col = letters.length > 0 ? columnNumber(letters.toUpperCase()) : undefined;
  if (col === 0) return undefined;
  if (row === undefined && col === undefined) return undefined;
  return {
    ...(row !== undefined ? { row: row - 1 } : {}),
    ...(col !== undefined ? { col: col - 1 } : {}),
  };
}

/**
 * The area of an `@ref`: one cell, two cells, whole columns (`B:B`), or whole rows (`1:2`), with
 * ends in either order; undefined when it names no range: more than one `:`, a mix of a column
 * and a row, or a column or a row alone with no `:`.
 */
function refArea(ref: string | undefined): Area | undefined {
  if (ref === undefined) return undefined;
  const ends = ref.split(':');
  if (ends.length > 2) return undefined;
  const from = refEnd(ends[0]!);
  const to = refEnd(ends[1] ?? ends[0]!);
  if (!from || !to) return undefined;
  const cells = from.row !== undefined && from.col !== undefined;
  if (cells !== (to.row !== undefined && to.col !== undefined)) return undefined;
  if (cells)
    return {
      top: Math.min(from.row!, to.row!),
      left: Math.min(from.col!, to.col!),
      bottom: Math.max(from.row!, to.row!),
      right: Math.max(from.col!, to.col!),
    };
  if (ends.length !== 2) return undefined;
  if (from.col !== undefined && to.col !== undefined)
    return {
      top: 0,
      left: Math.min(from.col, to.col),
      bottom: MAX_ROWS - 1,
      right: Math.max(from.col, to.col),
    };
  if (from.row !== undefined && to.row !== undefined)
    return {
      top: Math.min(from.row, to.row),
      left: 0,
      bottom: Math.max(from.row, to.row),
      right: MAX_COLS - 1,
    };
  return undefined;
}

const inArea = (a: Area, row: number, col: number): boolean =>
  row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** Whether an array formula covers only its own cell (`@ref`, `ST_Ref`). */
function arrayIsOwnCell(f: Element, row: number, col: number): boolean {
  const a = refArea(attr(f, 'ref'));
  return !!a && a.top === row && a.bottom === row && a.left === col && a.right === col;
}

/**
 * The master of one shared group: its cell, its range, and its decoded text, undefined when its
 * `x:f` has an element child. A null entry means the group has no single valid master.
 */
type SharedMaster = { readonly entry: CellEntry; readonly area: Area; readonly text?: string };

/**
 * Whether two of `areas` share a cell. The areas are sorted by top row; a segment tree over the
 * columns keeps the greatest bottom row of the earlier areas that cover each column, so an area
 * meets an earlier one when its columns hold a bottom row at or below its top row. The cost is
 * `n log n` for `n` areas, whatever their size.
 */
function anyOverlap(areas: readonly Area[]): boolean {
  if (areas.length < 2) return false;
  const sorted = [...areas].sort((a, b) => a.top - b.top);
  let size = 1;
  while (size < MAX_COLS) size *= 2;
  // `low[n]`: the greatest bottom row in the columns of node `n`; `tag[n]`: one that covers them
  // all. -1 is none.
  const low = new Int32Array(2 * size).fill(-1);
  const tag = new Int32Array(2 * size).fill(-1);
  const query = (n: number, l: number, r: number, a: Area): number => {
    if (a.right < l || r < a.left) return -1;
    if (a.left <= l && r <= a.right) return low[n]!;
    const m = (l + r) >> 1;
    return Math.max(tag[n]!, query(2 * n, l, m, a), query(2 * n + 1, m + 1, r, a));
  };
  const update = (n: number, l: number, r: number, a: Area): void => {
    if (a.right < l || r < a.left) return;
    if (a.left <= l && r <= a.right) {
      low[n] = Math.max(low[n]!, a.bottom);
      tag[n] = Math.max(tag[n]!, a.bottom);
      return;
    }
    const m = (l + r) >> 1;
    update(2 * n, l, m, a);
    update(2 * n + 1, m + 1, r, a);
    low[n] = Math.max(tag[n]!, low[2 * n]!, low[2 * n + 1]!);
  };
  for (const a of sorted) {
    if (query(1, 0, size - 1, a) >= a.top) return true;
    update(1, 0, size - 1, a);
  }
  return false;
}

/**
 * The masters of the shared groups of one worksheet by group index, in one pass over its cells.
 * Every group is null when two master ranges overlap (18.3.1.40).
 */
function sharedMasters(index: SheetIndex): ReadonlyMap<string, SharedMaster | null> {
  const out = new Map<string, SharedMaster | null>();
  const areas: Area[] = [];
  for (const entry of index.cells.values()) {
    const f = child(entry.el, 'x:f');
    if (!f || attr(f, 't') !== 'shared' || attr(f, 'ref') === undefined) continue;
    const area = refArea(attr(f, 'ref'));
    // Every master range counts for overlap, also one of a duplicate or an invalid group. A
    // formula with no @si shares nothing (18.3.1.40): it is no master.
    if (area && attr(f, 'si') !== undefined) areas.push(area);
    const si = sharedKeyOf(f);
    if (si === undefined) continue;
    // A second master with a malformed range still makes the group ambiguous.
    if (out.has(si) || !area || !inArea(area, entry.row, entry.col)) {
      out.set(si, null);
      continue;
    }
    const plain = plainText(f);
    out.set(si, { entry, area, text: plain === undefined ? undefined : decodeXstring(plain) });
  }
  if (anyOverlap(areas)) for (const si of out.keys()) out.set(si, null);
  return out;
}

/**
 * The formula identity of a cell (18.3.1.40): its decoded text (`ST_Xstring`, 22.9.2.19). For a
 * shared child, the child text is ignored and the master overrides: the decoded master text
 * moved by the offset of the child, when the child is inside the master range. The group indexes
 * compare as numbers. An `x:f` with an element child has no single text, so it has no identity.
 */
function formulaIdentity(
  entry: CellEntry,
  f: Element,
  type: string,
  masters: () => ReadonlyMap<string, SharedMaster | null>,
  at: string
): string | Refusal {
  const own = plainText(f);
  if (own === undefined)
    return refusal('cell-alternate-content', 'the formula text holds markup', at);
  // Only @t="shared" together with @si makes a cell share a formula
  // (x:f, CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). Keep the stored @t.
  const raw = type === 'shared' ? attr(f, 'si') : undefined;
  if (raw === undefined) {
    const text = decodeXstring(own);
    return text.length > 0 ? text : refusal('bad-reference', 'the formula has no text', at);
  }
  const si = sharedIndexKey(raw);
  if (si === undefined)
    return refusal('shared-formula', 'the shared formula has an invalid group index (@si)', at);
  const master = masters().get(si);
  if (master === null)
    return refusal('shared-formula', 'the shared group has no single valid master', at);
  if (!master || !inArea(master.area, entry.row, entry.col))
    return refusal('shared-formula', 'no master range of the shared group holds the cell', at);
  if (master.text === undefined)
    return refusal('cell-alternate-content', 'the shared master formula text holds markup', at);
  if (!master.text.length) return refusal('bad-reference', 'the formula has no text', at);
  if (master.entry === entry) return master.text;
  const moved = moveFormula(master.text, {
    rows: entry.row - master.entry.row,
    cols: entry.col - master.entry.col,
  });
  return moved.ok
    ? moved.text
    : refusal('bad-reference', 'the shared master formula cannot be moved to the cell', at);
}

/** The cell with `x:v` holding `v` after its `x:f`, and `@t` set to `t`. */
function withResult(ids: IdSource, el: Element, t: string | undefined, v: string): Element {
  const old = el.children.find((n) => isX(n, 'v'));
  const value: Element = old
    ? { ...old, children: [textNode(ids, v)] }
    : smlElement(ids, 'v', el.kind, [], [textNode(ids, v)]);
  const children: Node[] = [];
  for (const n of el.children) {
    if (n === old) continue;
    children.push(n);
    if (isX(n, 'f')) children.push(value);
  }
  return withAttr({ ...el, children }, 't', t);
}

/**
 * The first `x:f` of a part that is not in `allowed`, or undefined: one pass over the elements,
 * with an explicit stack. It finds a formula that the sheet index does not read as the direct
 * `x:f` of a cell, inside markup compatibility content or in an element of another namespace
 * that a reader can unwrap (Part 3, 7.3 and 9.2), and a formula outside `x:sheetData`.
 */
function hiddenFormula(root: Element, allowed: ReadonlySet<Element>): Element | undefined {
  const stack: Element[] = [root];
  while (stack.length > 0) {
    const el = stack.pop()!;
    for (const n of el.children) {
      if (n.type !== 'element') continue;
      if (n.ns === NS.x && n.local === 'f') {
        if (!allowed.has(n)) return n;
        continue;
      }
      if (n.children.length > 0) stack.push(n);
    }
  }
  return undefined;
}

/** `x:sheetCalcPr/@fullCalcOnLoad` set (`'1'`) or cleared (undefined) on a worksheet part. */
function withSheetFlag(
  part: XmlPart,
  sheetData: Element,
  flag: '1' | undefined,
  ids: IdSource
): XmlPart {
  const root = part.root;
  const calcPr = child(root, 'x:sheetCalcPr');
  if (calcPr) {
    if (attr(calcPr, 'fullCalcOnLoad') === flag) return part;
    const next = withAttr(calcPr, 'fullCalcOnLoad', flag);
    return { ...part, root: withChild(root, root.children.indexOf(calcPr), next) };
  }
  if (flag === undefined) return part;
  const el = smlElement(ids, 'sheetCalcPr', root.kind, [
    { ns: '', local: 'fullCalcOnLoad', value: '1' },
  ]);
  const at = root.children.indexOf(sheetData) + 1;
  return { partName: part.partName, root: withChild(root, at, el, true), nextId: ids.next };
}

/** The workbook part with the flags of a current or an incomplete calculation (18.2.2). */
function withWorkbookFlags(part: XmlPart, current: boolean): XmlPart {
  if (current) {
    const calcPr = child(part.root, 'x:calcPr');
    if (!calcPr) return part;
    let next = withAttr(calcPr, 'fullCalcOnLoad', undefined);
    const completed = attr(calcPr, 'calcCompleted');
    if (completed !== undefined && completed !== '1' && completed !== 'true')
      next = withAttr(next, 'calcCompleted', '1');
    if (next === calcPr) return part;
    return { ...part, root: withChild(part.root, part.root.children.indexOf(calcPr), next) };
  }
  const flagged = withFullCalcOnLoadPart(part) ?? part;
  const calcPr = child(flagged.root, 'x:calcPr')!;
  if (attr(calcPr, 'calcCompleted') === '0') return flagged;
  const next = withAttr(calcPr, 'calcCompleted', '0');
  return { ...flagged, root: withChild(flagged.root, flagged.root.children.indexOf(calcPr), next) };
}

/**
 * Whether the write can name the one place of a calculation property: at most one child of the
 * root, and none inside markup compatibility content or another element that a reader can unwrap
 * or ignore (`propertyPlaces`). Otherwise the write cannot tell which one a reader reads, and a
 * new property beside a wrapped one makes two after unwrapping, so it is refused and the part
 * stays as it is.
 */
function onePlace(root: Element, local: 'calcPr' | 'sheetCalcPr'): boolean {
  const places = propertyPlaces(root, local);
  return places.wrapped === 0 && places.direct.length <= 1;
}

/**
 * Why the write cannot record a current workbook, or undefined. The sheet
 * list (`x:sheets`, `CT_Sheets`, ECMA-376 Part 1, 18.2.20) must be one direct child of the
 * workbook root with only direct `x:sheet` children (18.2.19), each with an `r:id` that names a
 * part of the package. A list or a sheet inside markup compatibility content, or inside another
 * element that a reader can unwrap (Part 3, 7.3, 7.5 and 9.2), is a sheet that the workbook
 * index does not read, so a reader can see a sheet that the write never checked. Every sheet that
 * can hold a formula, also one kept as bytes, must be named and current. Then every
 * workbook relationship to a sheet part (its type names a worksheet, a chartsheet, a dialog sheet
 * or a macro sheet) whose part can hold a formula must name a part of a current named sheet, so
 * a part that only a hidden or unclear entry names keeps the workbook incomplete.
 */
function completionBlocker(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  main: XmlPart,
  currentParts: ReadonlySet<string>
): Refusal | undefined {
  const lists = propertyPlaces(main.root, 'sheets');
  const list = lists.direct[0];
  const unclearList =
    lists.wrapped > 0 ||
    lists.direct.length !== 1 ||
    list!.children.some((n) => n.type === 'element' && !(n.ns === NS.x && n.local === 'sheet')) ||
    index.sheets.some((s) => s.relId === undefined || s.partName === undefined);
  if (unclearList)
    return refusal(
      'bad-value',
      'the workbook is not current: its sheet list is inside markup compatibility content, repeated, or names a sheet with no part',
      main.partName
    );
  for (const sheet of index.sheets)
    if (sheetPartMayHoldFormula(pkg, sheet.partName) && !currentParts.has(sheet.partName!))
      return refusal(
        'bad-value',
        'the workbook is not current: a sheet with formulas is not',
        sheet.name
      );
  for (const rel of relationshipsOf(pkg, main.partName)) {
    if (rel.external || rel.target === undefined || !SHEET_REL.test(rel.type)) continue;
    if (currentParts.has(rel.target) || !sheetPartMayHoldFormula(pkg, rel.target)) continue;
    return refusal(
      'bad-value',
      'the workbook is not current: a sheet part with formulas is not a current named sheet',
      rel.target
    );
  }
  return undefined;
}

/**
 * The relationship types of sheet parts: the last segment of the type ends in `sheet`, as the
 * worksheet, chartsheet, dialog sheet and macro sheet relationships do.
 */
const SHEET_REL = /sheet$/i;

/** The worksheet part of a sheet entry of the pinned workbook index, or a refusal. */
function sheetPart(
  pkg: XlsxPackage,
  entry: SheetEntry | undefined,
  name: string
): { part: XmlPart; index: SheetIndex; sheetData: Element } | Refusal {
  const part = xmlPartOf(pkg, entry?.partName);
  if (!entry || !part || entry.kind !== 'worksheet')
    return refusal('unknown-sheet', `no worksheet named ${JSON.stringify(name)}`);
  const index = sheetIndex(part);
  if (index.problems.length > 0)
    return refusal(
      'invalid-sheet',
      `${entry.name}: ${index.problems[0]!.code} at ${index.problems[0]!.at ?? '?'}`
    );
  if (!index.sheetData)
    return refusal('invalid-sheet', `${entry.name}: the sheet has no x:sheetData`);
  return { part, index, sheetData: index.sheetData };
}

/**
 * The worksheet part of `s` with its results and its flag, read from the pinned part only, or a
 * refusal. It reads the cells that `s` names, and for a current sheet the cells and the elements
 * of the part once. It rewrites only the rows that change.
 */
function sheetWithResults(
  pkg: XlsxPackage,
  entry: SheetEntry | undefined,
  s: CachedSheet
): { ok: true; part: XmlPart } | Refusal {
  const target = sheetPart(pkg, entry, s.sheet);
  if ('ok' in target) return target;
  const { part, index, sheetData } = target;
  if (!onePlace(part.root, 'sheetCalcPr'))
    return refusal(
      'invalid-part',
      'x:sheetCalcPr is inside markup compatibility content or repeated: its flag has no one place',
      s.sheet
    );
  const ids = new IdSource(part);
  let masters: ReadonlyMap<string, SharedMaster | null> | undefined;
  const mastersOf = () => (masters ??= sharedMasters(index));
  // The new cells by their row element, and the direct `x:f` of each cell with a result.
  const rows = new Map<Element, { row: number; cells: Map<Element, Element> }>();
  const resolved = new Set<Element>();
  const named = new Set<number>();
  for (const c of s.cells) {
    const where = typeof c.ref === 'string' ? parseCellRef(c.ref) : null;
    if (!where) return refusal('bad-reference', `${JSON.stringify(c.ref)} is not a cell`);
    const at = `${s.sheet}!${formatCellRef(where)}`;
    const key = cellKey(where.row, where.col);
    if (named.has(key)) return refusal('bad-reference', 'the write names the cell twice', at);
    named.add(key);
    const cell: CellEntry | undefined = index.cells.get(key);
    if (!cell) return refusal('bad-reference', 'the sheet holds no cell there', at);
    const blocked = cellBlocker(cell.el, at);
    if (blocked) return blocked;
    const f = child(cell.el, 'x:f')!;
    const type = formulaType(f);
    if (type !== 'normal' && type !== 'shared' && type !== 'array')
      return refusal('bad-reference', `a formula of type ${type} takes no result`, at);
    if (type === 'array' && attr(f, 'ref') === undefined)
      return refusal('bad-reference', 'the array formula names no range', at);
    if (s.current && type === 'array' && !arrayIsOwnCell(f, cell.row, cell.col))
      return refusal(
        'bad-value',
        'the sheet is not current: an array formula covers other cells',
        at
      );
    const text = formulaIdentity(cell, f, type, mastersOf, at);
    if (typeof text !== 'string') return text;
    const formula = c.formula;
    if (!formula || formula.type !== type || formula.text !== text)
      return refusal('stale-revision', 'the cell holds another formula than the result names', at);
    if (c.result === null) continue;
    const value = valueText(c.result, at);
    if ('ok' in value) return value;
    // A result replaces the children of `x:v`: a value with an element child keeps it only when
    // the cell keeps its cache, so the write is refused and the cell stays unresolved.
    const old = child(cell.el, 'x:v');
    if (old && plainText(old) === undefined)
      return refusal('cell-alternate-content', 'the cached value holds markup', at);
    resolved.add(f);
    const next = withResult(ids, cell.el, value.t, value.v);
    if (sameNode(cell.el, next)) continue;
    let group = rows.get(cell.rowEl);
    if (!group) rows.set(cell.rowEl, (group = { row: cell.row, cells: new Map() }));
    group.cells.set(cell.el, next);
  }
  if (s.current) {
    // The proof of a current sheet: each formula cell holds one direct `x:f` with a result here,
    // and the part holds no other `x:f`.
    for (const { el, row, col } of index.cells.values()) {
      const f = child(el, 'x:f');
      if (f && !resolved.has(f))
        return refusal(
          'bad-value',
          'the sheet is not current: a formula has no result',
          `${s.sheet}!${formatCellRef({ row, col })}`
        );
    }
    if (part.root.ns !== NS.x || hiddenFormula(part.root, resolved))
      return refusal(
        'bad-value',
        'the sheet is not current: a formula is outside its cells',
        s.sheet
      );
  }
  let out = part;
  if (rows.size > 0) {
    // One pass over the children of `x:sheetData`: each changed row keeps its place.
    const children: Node[] = sheetData.children.slice();
    const edits: RowEdit[] = [];
    for (let i = 0; i < children.length; i += 1) {
      const node = children[i]!;
      const group = node.type === 'element' ? rows.get(node) : undefined;
      if (!group) continue;
      const after: Element = {
        ...(node as Element),
        children: (node as Element).children.map(
          (n) => (n.type === 'element' && group.cells.get(n)) || n
        ),
      };
      children[i] = after;
      edits.push({ row: group.row + 1, before: node as Element, after, beforeAt: i, afterAt: i });
    }
    edits.sort((a, b) => a.row - b.row);
    out = withSheetData(part, { ...sheetData, children }, ids, edits);
  }
  const data = child(out.root, 'x:sheetData')!;
  out = withSheetFlag(out, data, s.current ? undefined : '1', ids);
  if (out === part) return { ok: true, part };
  return { ok: true, part: out.nextId === ids.next ? out : { ...out, nextId: ids.next } };
}

/**
 * The package with `results` written: the cell results, then the sheet flags, then the workbook
 * flags. It reads one workbook index of the pinned package, writes each worksheet from its pinned
 * part, and builds the output package once. A refusal changes nothing. The caller checks the
 * touched parts.
 */
export function applyCachedResults(
  pkg: XlsxPackage,
  results: CachedResults
): { readonly ok: true; readonly pkg: XlsxPackage } | Refusal {
  const index = workbookIndex(pkg);
  const main = xmlPartOf(pkg, index?.mainPart);
  if (!index || !main) return refusal('unsupported-package', 'the package has no workbook part');
  if (!onePlace(main.root, 'calcPr'))
    return refusal(
      'invalid-part',
      'x:calcPr is inside markup compatibility content or repeated: its flags have no one place',
      main.partName
    );
  if (!Array.isArray(results.sheets) || typeof results.workbookCurrent !== 'boolean')
    return refusal('bad-value', 'the results name sheets and whether the workbook is current');
  const seen = new Set<string>();
  const currentParts = new Set<string>();
  const written = new Map<string, XmlPart>();
  for (const s of results.sheets) {
    if (typeof s.sheet !== 'string' || typeof s.current !== 'boolean' || !Array.isArray(s.cells))
      return refusal('bad-value', 'a sheet of the results has a name, a current state, and cells');
    const key = sheetNameKey(s.sheet);
    if (seen.has(key)) return refusal('bad-value', 'the results name the sheet twice', s.sheet);
    seen.add(key);
    const entry = sheetByName(index, s.sheet);
    const r = sheetWithResults(pkg, entry, s);
    if (!r.ok) return r;
    const partName = r.part.partName;
    if (written.has(partName))
      return refusal('bad-value', 'two sheets of the results name one part', s.sheet);
    written.set(partName, r.part);
    if (s.current) currentParts.add(partName);
  }
  if (results.workbookCurrent) {
    const blocked = completionBlocker(pkg, index, main, currentParts);
    if (blocked) return blocked;
  }
  const flagged = withWorkbookFlags(main, results.workbookCurrent);
  const parts = new Map(pkg.parts);
  let changed = flagged !== main;
  if (changed) parts.set(main.partName, { kind: 'xml', partName: main.partName, xml: flagged });
  for (const [partName, part] of written) {
    if (part === xmlPartOf(pkg, partName)) continue;
    parts.set(partName, { kind: 'xml', partName, xml: part });
    changed = true;
  }
  return { ok: true, pkg: changed ? { parts } : pkg };
}
