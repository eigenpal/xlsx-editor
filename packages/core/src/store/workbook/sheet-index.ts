// The cell index of one worksheet (design D2): cell reference to cell node, and row number to
// row node, built from the `x:row` and `x:c` elements that exist.
//
// Nothing here allocates or loops by a value that the file states: `x:dimension/@ref`,
// `x:row/@spans`, `x:col/@min` and `@max`, and merged ranges are never read. A sheet with three
// cells and a dimension of `A1:XFD1048576` costs three cells of work.
//
// A cell or row without `@r` follows the one before it (quick reference, "Cells and values").
// The schema makes both optional (sml.xsd): `x:row/@r` is an `xsd:unsignedInt` (`CT_Row`), and
// `x:c/@r` is an `ST_CellRef` (`CT_Cell`).
// Two cells with one reference, cells out of order, or a reference outside the grid are invalid
// input: the index records each problem and keeps the first cell for a reference. A row that
// repeats or goes back is left out of the index with its cells. Every consumer reads
// `problems`: the store refuses edits to a sheet that has one, and the viewer reports it. The
// engine never guesses an order. A row skipped for a bad number does not advance the row
// counter, so a following row without `@r` takes the number after the last good row.
//
// The index is persistent (change `workbook-action-performance`, task 2.2). The rows are a radix
// tree with summaries (`row-trie.ts`), and an edit shares every unchanged row record and block
// with the previous revision. The index of a part depends only on its `x:sheetData` (`CT_SheetData`,
// ECMA-376 Part 1, 18.3.1.80), so a part whose `x:sheetData` is the same element as one already
// indexed reuses that index. A typed update point records the `x:row` elements (`CT_Row`,
// 18.3.1.73) that it changed (`row-delta.ts`), and the index of the next revision is derived
// there from the previous index and the changed rows: each changed row is indexed again, by the
// same rule as a full build, and placed in the tree. The derivation refuses, and the next read
// builds the index again in full, when the previous index has a problem, a changed row has one,
// a changed row is not where the record says, or a row without `@r` would take another number.
// Each such full build records its reason (`sheetIndexTestRecorder().fallbacks`).

import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child } from '../package/query.ts';
import { MAX_COLS, MAX_ROWS, parseCellRef } from '../cell-ref.ts';
import { NS } from '../package/namespaces.ts';
import { countWork } from '../work-probe.ts';
import {
  forEachRecord,
  hiddenBetween,
  lowerBoundInt,
  recordAfter,
  recordAt,
  recordBefore,
  records,
  recordsBetween,
  rowRecord,
  treeOf,
  withRecord,
  type CellEntry,
  type RowNode,
  type RowRecord,
} from './row-trie.ts';
import { rowDeltaOfSheetData, type RowDelta } from './row-delta.ts';
import { buildColumnSets, columnSetsAfter, type ColumnSets } from './column-sets.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

export type { CellEntry, RowRecord } from './row-trie.ts';

/** A problem with the cell structure of a sheet, recorded with the reference where it is. */
export interface SheetProblem {
  readonly code:
    | 'bad-row-number'
    | 'row-out-of-order'
    | 'bad-cell-reference'
    | 'cell-in-wrong-row'
    | 'cell-out-of-order'
    | 'duplicate-cell'
    /**
     * Rows or cells inside a markup-compatibility wrapper, or inside an element of another
     * namespace that a reader can unwrap: kept verbatim, not indexed.
     */
    | 'wrapped-content';
  /** The cell reference or the row number, as the file wrote it, when there is one. */
  readonly at?: string;
}

/** The index of one worksheet. */
export interface SheetIndex {
  readonly partName: string;
  readonly root: Element;
  /** `x:sheetData`, when the sheet has one in place. */
  readonly sheetData: Element | undefined;
  /** Cells by {@link cellKey}, in document order. */
  readonly cells: ReadonlyMap<number, CellEntry>;
  /** Row elements by 0-based row, ascending. */
  readonly rows: ReadonlyMap<number, Element>;
  /** Cell keys in document order. */
  readonly order: readonly number[];
  /**
   * The number of indexed cells with a direct `x:f` child, counted in the same pass. It skips
   * the cells that the index skips and an `x:f` inside `mc:AlternateContent` in a cell. So the
   * stale flag reads `workbookHasFormula`, and the notice reads `sheetMayHoldFormula`.
   */
  readonly formulas: number;
  readonly problems: readonly SheetProblem[];
}

/** The map key of a cell: unique for every cell of the grid, and ordered row by row. */
export const cellKey = (row: number, col: number): number => row * MAX_COLS + col;

/** The row and column of a {@link cellKey}. */
export function keyAddress(key: number): { row: number; col: number } {
  return { row: Math.floor(key / MAX_COLS), col: key % MAX_COLS };
}

/** A positive decimal integer of up to seven digits, or undefined. No regex, no `Number()`. */
function rowNumber(raw: string | undefined): number | undefined {
  if (raw === undefined || raw.length === 0 || raw.length > 7) return undefined;
  let n = 0;
  for (let i = 0; i < raw.length; i += 1) {
    const c = raw.charCodeAt(i);
    if (c < 48 || c > 57) return undefined;
    n = n * 10 + (c - 48);
  }
  return n >= 1 && n <= MAX_ROWS ? n : undefined;
}

/** Why the index of a part was built in full and not derived or reused. */
export type SheetIndexRebuild =
  /** No typed update point recorded the rows of the part: the first read of a part. */
  | 'no-record'
  /** The previous revision was released before the index of the next one was derived. */
  | 'released'
  /** The record of changed rows does not match the two `x:sheetData` elements. */
  | 'not-verified'
  /** The previous revision has no index to derive from. */
  | 'no-previous-index'
  /** The previous index, or a changed row, has a problem: only a full build reports it. */
  | 'problems'
  /** A changed row is not the row that the previous index holds, or not where it says. */
  | 'mismatch'
  /** A row without `@r` would take another number after the change. */
  | 'unpinned-row';

const REBUILDS: readonly SheetIndexRebuild[] = [
  'no-record',
  'released',
  'not-verified',
  'no-previous-index',
  'problems',
  'mismatch',
  'unpinned-row',
];

/**
 * The cells of an index, by {@link cellKey}, over its row tree. Each walk skips the rows that
 * hold no cell (a row kept for its height or its format only), so it costs the rows with cells.
 */
class CellMap implements ReadonlyMap<number, CellEntry> {
  // A native private field: the tree is not enumerable, so a serializer or a spread of the
  // map never walks the rows.
  readonly #tree: RowNode | undefined;
  constructor(tree: RowNode | undefined) {
    this.#tree = tree;
  }
  get size(): number {
    return this.#tree?.cellCount ?? 0;
  }
  get(key: number): CellEntry | undefined {
    if (!Number.isInteger(key) || key < 0) return undefined;
    const row = Math.floor(key / MAX_COLS);
    const record = recordAt(this.#tree, row);
    if (!record) return undefined;
    const col = key - row * MAX_COLS;
    const i = lowerBoundInt(record.cols, col);
    return record.cols[i] === col ? record.byCol[i] : undefined;
  }
  has(key: number): boolean {
    return this.get(key) !== undefined;
  }
  *entries(): MapIterator<[number, CellEntry]> {
    for (const r of records(this.#tree, 'cellCount'))
      for (const e of r.cells) yield [cellKey(e.row, e.col), e];
  }
  *keys(): MapIterator<number> {
    for (const r of records(this.#tree, 'cellCount'))
      for (const e of r.cells) yield cellKey(e.row, e.col);
  }
  *values(): MapIterator<CellEntry> {
    for (const r of records(this.#tree, 'cellCount')) yield* r.cells;
  }
  [Symbol.iterator](): MapIterator<[number, CellEntry]> {
    return this.entries();
  }
  forEach(
    fn: (value: CellEntry, key: number, map: ReadonlyMap<number, CellEntry>) => void,
    thisArg?: unknown
  ): void {
    forEachRecord(
      this.#tree,
      (r) => {
        for (const e of r.cells) fn.call(thisArg, e, cellKey(e.row, e.col), this);
      },
      'cellCount'
    );
  }
}

/**
 * The row elements of an index, by 0-based row, over its row tree. Each walk keeps the rows
 * that hold no cell: a row with no cell is still a row of the sheet.
 */
class RowMap implements ReadonlyMap<number, Element> {
  // A native private field: the tree is not enumerable, so a serializer or a spread of the
  // map never walks the rows.
  readonly #tree: RowNode | undefined;
  constructor(tree: RowNode | undefined) {
    this.#tree = tree;
  }
  get size(): number {
    return this.#tree?.rows ?? 0;
  }
  get(row: number): Element | undefined {
    return recordAt(this.#tree, row)?.el;
  }
  has(row: number): boolean {
    return recordAt(this.#tree, row) !== undefined;
  }
  *entries(): MapIterator<[number, Element]> {
    for (const r of records(this.#tree)) yield [r.row, r.el];
  }
  *keys(): MapIterator<number> {
    for (const r of records(this.#tree)) yield r.row;
  }
  *values(): MapIterator<Element> {
    for (const r of records(this.#tree)) yield r.el;
  }
  [Symbol.iterator](): MapIterator<[number, Element]> {
    return this.entries();
  }
  forEach(
    fn: (value: Element, key: number, map: ReadonlyMap<number, Element>) => void,
    thisArg?: unknown
  ): void {
    forEachRecord(this.#tree, (r) => fn.call(thisArg, r.el, r.row, this));
  }
}

/** The index of one `x:sheetData` element: shared by every part that holds it. */
interface Core {
  readonly tree: RowNode | undefined;
  readonly problems: readonly SheetProblem[];
  readonly cells: CellMap;
  readonly rows: RowMap;
  /** `order`, made on the first read. */
  order?: readonly number[];
  /** The valued rows of each column, made on the first read (`valuedColumnsOf`). */
  columns?: ColumnSets;
}

/** The cell keys of a core in document order, made on the first read and kept on the core. */
function orderOf(core: Core): readonly number[] {
  if (!core.order) {
    const order: number[] = [];
    forEachRecord(
      core.tree,
      (r) => {
        for (const e of r.cells) order.push(cellKey(e.row, e.col));
      },
      'cellCount'
    );
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      countWork('sheetIndexOrderCopies');
      countWork('sheetIndexOrderEntries', order.length);
    }
    core.order = order;
  }
  return core.order;
}

/**
 * The index of a part, with `order` made on the first read from the shared core. `order` is an
 * enumerable own property, as on a plain index object, so a spread copy (`{ ...index }`) holds
 * it. Its getter holds only the core of this index, never another index.
 */
class Index implements SheetIndex {
  readonly cells: ReadonlyMap<number, CellEntry>;
  readonly rows: ReadonlyMap<number, Element>;
  declare readonly order: readonly number[];
  readonly formulas: number;
  readonly problems: readonly SheetProblem[];
  constructor(
    readonly partName: string,
    readonly root: Element,
    readonly sheetData: Element | undefined,
    core: Core
  ) {
    this.cells = core.cells;
    this.rows = core.rows;
    Object.defineProperty(this, 'order', {
      enumerable: true,
      configurable: false,
      get: () => orderOf(core),
    });
    this.formulas = core.tree?.formulas ?? 0;
    this.problems = core.problems;
  }
}

const cache = new WeakMap<XmlPart, SheetIndex>();
/** The core of each indexed `x:sheetData` element. */
const cores = new WeakMap<Element, Core>();
/** The core of each index that `sheetIndex` made. Any other object takes the slow paths. */
const coreOfIndex = new WeakMap<SheetIndex, Core>();
/** Why the derivation of the index of an `x:sheetData` element refused. */
const refused = new WeakMap<Element, SheetIndexRebuild>();

// Work counters for tests, as PPTX Editor's `nodeIndexTestRecorder`
// (`packages/core/src/store/store/node-index.ts` at d4502552): a count is exact on every machine,
// a wall-clock limit is not.
let sheetIndexBuilds = 0;
let sheetIndexCells = 0;
const rebuilds = new Map<SheetIndexRebuild, number>();

/** @internal Counts the full builds of `sheetIndex`, the cells that they index, and why. */
export function sheetIndexTestRecorder(): {
  readonly builds: number;
  readonly cells: number;
  /** The full builds for each reason. */
  readonly fallbacks: Readonly<Record<SheetIndexRebuild, number>>;
  reset(): void;
} {
  return {
    get builds() {
      return sheetIndexBuilds;
    },
    get cells() {
      return sheetIndexCells;
    },
    get fallbacks() {
      const out = {} as Record<SheetIndexRebuild, number>;
      for (const r of REBUILDS) out[r] = rebuilds.get(r) ?? 0;
      return out;
    },
    reset() {
      sheetIndexBuilds = 0;
      sheetIndexCells = 0;
      rebuilds.clear();
    },
  };
}

/**
 * Whether a child of `x:sheetData` or `x:row` that is not a row or a cell can hold rows or cells:
 * `mc:AlternateContent` (ECMA-376 Part 3, 7.5), or an element of another namespace with a
 * possible row (x:row, CT_Row, Part 1, 18.3.1.73) or cell (x:c, CT_Cell, 18.3.1.4).
 * A ProcessContent name pair on an ancestor can expose children of an ignored element
 * (Part 3, 7.3, 9.2, 9.4). The first SpreadsheetML element on each path ends that search.
 * Text inside an opaque note cannot turn into a row or cell. Visit each element at most once.
 */
function holdsWrappedContent(node: Element): boolean {
  if (node.ns === NS.mc) return true;
  if (node.ns === NS.x) return false;
  const stack: Element[] = [node];
  for (let el = stack.pop(); el; el = stack.pop()) {
    for (const k of el.children) {
      if (k.type !== 'element') continue;
      if (k.ns === NS.x) {
        if (k.local === 'row' || k.local === 'c') return true;
        continue;
      }
      stack.push(k);
    }
  }
  return false;
}

/**
 * The record of one `x:row` at 0-based `row`, with the problems of its cells added to
 * `problems`. The one rule of a full build and of a derived index.
 */
function indexRow(rowNode: Element, row: number, problems: SheetProblem[]): RowRecord {
  const cells: CellEntry[] = [];
  let formulas = 0;
  let unresolved = 0;
  let lastCol = -1;
  let inOrder = true;
  // The columns of the row, made only at the first cell out of order: a row in order needs no
  // lookup, and a row out of order costs one lookup for each cell, not a scan.
  let seen: Set<number> | undefined;
  for (const cellNode of rowNode.children) {
    if (cellNode.type !== 'element') continue;
    if (cellNode.kind !== 'cell') {
      if (holdsWrappedContent(cellNode))
        problems.push({ code: 'wrapped-content', at: String(row + 1) });
      continue;
    }
    const ref = attr(cellNode, 'r');
    let col: number;
    if (ref === undefined) col = lastCol + 1;
    else {
      const address = parseCellRef(ref);
      if (!address) {
        problems.push({ code: 'bad-cell-reference', at: ref.slice(0, 16) });
        continue;
      }
      if (address.row !== row) {
        problems.push({ code: 'cell-in-wrong-row', at: ref });
        continue;
      }
      col = address.col;
    }
    if (col >= MAX_COLS) {
      problems.push({ code: 'bad-cell-reference', at: ref ?? '' });
      continue;
    }
    // Only a cell at or before the last column can repeat one: the keys of a row are unique.
    if (col <= lastCol) {
      if (!seen) {
        seen = new Set<number>();
        for (const e of cells) seen.add(e.col);
      }
      if (seen.has(col)) {
        problems.push({ code: 'duplicate-cell', at: ref ?? '' });
        continue;
      }
      problems.push({ code: 'cell-out-of-order', at: ref ?? '' });
      inOrder = false;
    }
    lastCol = Math.max(lastCol, col);
    cells.push({ row, col, el: cellNode, rowEl: rowNode });
    seen?.add(col);
    if (!child(cellNode, 'x:f')) continue;
    formulas += 1;
    if (!child(cellNode, 'x:v')) unresolved += 1;
  }
  return rowRecord(row, rowNode, cells, formulas, inOrder, unresolved);
}

/** The core of `sheetData`, built in full. */
function buildCore(sheetData: Element | undefined): Core {
  const rows: RowRecord[] = [];
  const problems: SheetProblem[] = [];
  let cellTotal = 0;
  let lastRow = -1;
  for (const rowNode of sheetData?.children ?? []) {
    if (rowNode.type !== 'element') continue;
    if (rowNode.kind !== 'row') {
      if (holdsWrappedContent(rowNode)) problems.push({ code: 'wrapped-content' });
      continue;
    }
    const rawR = attr(rowNode, 'r');
    let row: number;
    if (rawR === undefined) row = lastRow + 1;
    else {
      const parsed = rowNumber(rawR);
      if (parsed === undefined) {
        problems.push({ code: 'bad-row-number', at: rawR.slice(0, 16) });
        continue;
      }
      row = parsed - 1;
    }
    if (row <= lastRow || row >= MAX_ROWS) {
      problems.push({ code: 'row-out-of-order', at: String(row + 1) });
      continue;
    }
    lastRow = row;
    const record = indexRow(rowNode, row, problems);
    if (typeof __XLSX_SHIPPING__ === 'undefined') cellTotal += record.cells.length;
    rows.push(record);
  }
  const tree = treeOf(rows);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    sheetIndexBuilds += 1;
    sheetIndexCells += cellTotal;
  }
  return { tree, problems, cells: new CellMap(tree), rows: new RowMap(tree) };
}

/** The nearest `x:row` sibling of child `at` of `parent` in direction `dir`, within 16 nodes. */
function rowSibling(parent: Element, at: number, dir: 1 | -1): Element | null | undefined {
  for (let i = at + dir, k = 0; i >= 0 && i < parent.children.length; i += dir, k += 1) {
    if (k >= 16) return undefined;
    const n = parent.children[i]!;
    if (n.type === 'element' && n.kind === 'row') return n;
  }
  return null;
}

/**
 * The core of the next revision, from the core of the previous one and the changed rows, or the
 * reason to build it in full. The cost is in the changed rows and the tree paths to them.
 */
function derive(previous: Core, delta: RowDelta): Core | SheetIndexRebuild {
  if (previous.problems.length > 0) return 'problems';
  const changed = new Set<number>();
  for (const c of delta.changes) changed.add(c.row - 1);
  let tree = previous.tree;
  let reindexed = 0;
  for (const c of delta.changes) {
    const row = c.row - 1;
    const old = recordAt(previous.tree, row);
    if (old?.el !== c.before) return 'mismatch';
    if (c.after) {
      const raw = attr(c.after, 'r');
      if (raw !== undefined) {
        if (rowNumber(raw) !== c.row) return 'mismatch';
      } else if (!c.before || (row > 0 && !recordAt(tree, row - 1))) {
        // Without `@r`, the row is the one after the row before it: the same row only when
        // that row stays.
        return 'unpinned-row';
      }
      const problems: SheetProblem[] = [];
      const record = indexRow(c.after, row, problems);
      if (problems.length > 0) return 'problems';
      if (typeof __XLSX_SHIPPING__ === 'undefined') reindexed += 1;
      tree = withRecord(tree, row, record);
    } else {
      tree = withRecord(tree, row, undefined);
      // A row without `@r` after a removed row would take the number of the removed row.
      const next = recordAt(previous.tree, row + 1);
      if (next && !changed.has(row + 1) && attr(next.el, 'r') === undefined) return 'unpinned-row';
    }
  }
  // Each changed row sits between the rows that the tree puts before and after it.
  for (const c of delta.changes) {
    if (!c.after) continue;
    const row = c.row - 1;
    const before = rowSibling(delta.sheetData, c.afterAt!, -1);
    const after = rowSibling(delta.sheetData, c.afterAt!, 1);
    if (before === undefined || after === undefined) return 'mismatch';
    if ((recordBefore(tree, row)?.el ?? null) !== before) return 'mismatch';
    if ((recordAfter(tree, row)?.el ?? null) !== after) return 'mismatch';
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('sheetIndexDeltas');
    countWork('sheetIndexRowsReindexed', reindexed);
  }
  const columns =
    previous.columns && columnSetsAfter(previous.columns, previous.tree, tree, delta.changes);
  return {
    tree,
    problems: [],
    cells: new CellMap(tree),
    rows: new RowMap(tree),
    ...(columns ? { columns } : {}),
  };
}

/** The core of `sheetData` from its delta, when the previous core is indexed. */
function derivedCore(sheetData: Element): Core | undefined {
  const delta = rowDeltaOfSheetData(sheetData);
  if ('miss' in delta) {
    refused.set(sheetData, delta.miss);
    return undefined;
  }
  const previous = cores.get(delta.previousSheetData);
  if (!previous) {
    refused.set(sheetData, 'no-previous-index');
    return undefined;
  }
  const core = derive(previous, delta);
  if (typeof core === 'string') {
    refused.set(sheetData, core);
    return undefined;
  }
  cores.set(sheetData, core);
  return core;
}

/**
 * @internal Derives the index of `sheetData` from its recorded delta while the previous
 * revision is reachable. A typed update point calls it after `recordRowDelta`, so the count of
 * work does not depend on when the previous revision is released. A refusal is remembered, and
 * the next read of the part builds the index in full with that reason.
 */
export function adoptRowDelta(sheetData: Element): void {
  if (!cores.has(sheetData) && !refused.has(sheetData)) derivedCore(sheetData);
}

/** The cell index of a worksheet part. Cached per part revision. */
export function sheetIndex(part: XmlPart): SheetIndex {
  const hit = cache.get(part);
  if (hit) return hit;
  const root = part.root;
  const sheetData = root.kind === 'worksheet' ? child(root, 'x:sheetData') : undefined;
  let core = sheetData ? cores.get(sheetData) : undefined;
  if (core) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('sheetIndexReuses');
  } else {
    if (sheetData && !refused.has(sheetData)) core = derivedCore(sheetData);
    if (!core) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') {
        const reason = (sheetData && refused.get(sheetData)) ?? 'no-record';
        rebuilds.set(reason, (rebuilds.get(reason) ?? 0) + 1);
        if (reason !== 'no-record') countWork('sheetIndexFallbacks');
      }
      core = buildCore(sheetData);
      if (sheetData) {
        cores.set(sheetData, core);
        refused.delete(sheetData);
      }
    }
  }
  const index = new Index(part.partName, root, sheetData, core);
  coreOfIndex.set(index, core);
  cache.set(part, index);
  return index;
}

/** @internal The row tree of an index that `sheetIndex` made, or undefined for another object. */
export function indexTree(sheet: SheetIndex): { readonly tree: RowNode | undefined } | undefined {
  return coreOfIndex.get(sheet);
}

/**
 * @internal Whether an indexed cell holds an `x:f` and no `x:v`, so it has no stored result
 * (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4). The count comes from the summary of the row tree.
 */
export const missesResult = (sheet: SheetIndex): boolean =>
  (coreOfIndex.get(sheet)?.tree?.unresolved ?? 0) > 0;

/**
 * @internal The valued rows of each column of an index that `sheetIndex` made, or undefined for
 * another object. Built in full on the first read of a sheet; after that each derived index
 * updates the sets of the previous one by its changed rows.
 */
export function valuedColumnsOf(sheet: SheetIndex): ColumnSets | undefined {
  const core = coreOfIndex.get(sheet);
  if (!core) return undefined;
  core.columns ??= buildColumnSets(core.tree);
  return core.columns;
}

/** @internal The record of row `row` (0-based) of an index that `sheetIndex` made. */
export function rowRecordOf(sheet: SheetIndex, row: number): RowRecord | undefined {
  return recordAt(coreOfIndex.get(sheet)?.tree, row);
}

/**
 * @internal The records of the rows from `top` to `bottom` (0-based), ascending, when `sheet` is
 * an index that `sheetIndex` made, or undefined for any other object. A record holds the cells of
 * its row in document order (`cells`) and in column order (`byCol`, with `cols`). The walk is
 * lazy, and its cost is in the rows that exist in the range, never in the rows that it names.
 */
export function rowsBetween(
  sheet: SheetIndex,
  top: number,
  bottom: number
): Iterable<RowRecord> | undefined {
  const core = coreOfIndex.get(sheet);
  return core ? recordsBetween(core.tree, top, bottom) : undefined;
}

/**
 * @internal The number of hidden rows (`x:row/@hidden`, 18.3.1.73) from `top` to `bottom`
 * (0-based), from the summaries of the index: no row is read. 0 for an object that `sheetIndex`
 * did not make.
 */
export const hiddenRowsBetween = (sheet: SheetIndex, top: number, bottom: number): number =>
  hiddenBetween(coreOfIndex.get(sheet)?.tree, top, bottom);

/**
 * The non-empty rows of the inclusive, zero-based interval, in row order.
 * Each row gives the indexed cells in column order. A formatted empty cell
 * counts as a cell (x:row and x:c, CT_Row and CT_Cell, ECMA-376 Part 1,
 * 18.3.1.73 and 18.3.1.4). The walk skips absent rows and empty subtrees.
 * An object that `sheetIndex` did not create has no row index.
 */
export function indexedCellRows(
  sheet: SheetIndex,
  top: number,
  bottom: number
): Iterable<readonly CellEntry[]> | undefined {
  const rows = cellRowsBetween(sheet, top, bottom);
  if (!rows) return undefined;
  return (function* () {
    for (const record of rows) yield record.byCol;
  })();
}

/**
 * @internal {@link rowsBetween} for a reader of cells only: it skips each row that holds no cell
 * and each subtree of such rows, so the cost is the rows of the range that hold cells. A reader
 * that also needs the empty rows, such as a clear that rewrites them, uses `rowsBetween`.
 */
export function cellRowsBetween(
  sheet: SheetIndex,
  top: number,
  bottom: number
): Iterable<RowRecord> | undefined {
  const core = coreOfIndex.get(sheet);
  return core ? recordsBetween(core.tree, top, bottom, true) : undefined;
}
