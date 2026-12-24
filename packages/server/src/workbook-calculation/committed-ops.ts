/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Work from released store operations, including the inverse operations of
// undo and redo. An edit changes a position in x:sheetData (CT_SheetData,
// ECMA-376 Part 1, 18.3.1.80), not just its old x:c (CT_Cell, 18.3.1.4).
// A restored x:row (CT_Row, 18.3.1.73) can cover more than the selection.
import {
  MAX_COLS,
  MAX_ROWS,
  attr,
  cellKey,
  indexedCellRows,
  parseCellRef,
  rangeBounds,
  sheetByName,
  xmlPartOf,
  type HistoryOp,
  type StoreChange,
} from '@xlsx-editor.dev/core/store';
import type { CellArea, CellRef } from '../formula-engine/source';
import {
  advanceNames,
  advanceSheetReader,
  canResolveStyle,
  preparedKeys,
} from '../workbook-source/sheet-reader';
import {
  markupCandidates,
  xsdBoolean,
  snapshotState,
  sheetIndexOf,
  type WorkbookSnapshot,
} from '../workbook-source/snapshot';
import type { DependencyIndex } from './dependency-index';
import { type GraphBudget } from './budget';

export interface GraphView {
  readonly owner?: object;
  readonly revision: number;
  readonly storeRevision: number;
  readonly snapshot: WorkbookSnapshot | null;
}
export interface Released {
  readonly owner?: object;
  readonly fromRevision: number;
  readonly toRevision: number;
  readonly change: StoreChange;
}

export interface ChangedSheet {
  readonly ordinal: number;
  readonly sheet: string;
  readonly keys: Set<number>;
  readonly ranges: CellArea[];
  readonly restored: Set<number>;
  readonly refresh: CellArea[];
}

export interface MetadataArea extends CellArea {
  readonly sheet: string;
}
function rowArea(sheet: string, row: number, last = row): MetadataArea {
  return { sheet, top: row, bottom: last, left: 0, right: MAX_COLS - 1 };
}
function columnArea(sheet: string, col: number, last = col): MetadataArea {
  return { sheet, top: 0, bottom: MAX_ROWS - 1, left: col, right: last };
}
export interface Touched {
  readonly sheets: Map<number, ChangedSheet>;
  readonly formats: MetadataArea[];
  readonly visibility: MetadataArea[];
  stylesRestored: boolean;
  structure: boolean;
}
export function location(sheet: string, key: number): CellRef {
  return { sheet, row: Math.floor(key / MAX_COLS), col: key % MAX_COLS };
}

// An unbounded change list must never become unbounded temporary storage.
// A wider update takes the same conservative path as an unknown operation.
const MAX_CHANGED_POSITIONS = 65536;
const MAX_PENDING_OPS = 8192;
export function* effects(
  old: WorkbookSnapshot,
  base: number,
  current: WorkbookSnapshot,
  revision: number,
  changes: Iterable<Released>,
  budget: GraphBudget,
  index: DependencyIndex,
  owner?: object
): Generator<undefined, Touched | null> {
  const state = snapshotState(old);
  const target = snapshotState(current);
  if (
    !state ||
    !target ||
    state.opened !== target.opened ||
    current.sheets.length !== old.sheets.length
  )
    return null;
  // A new x:si can make a formerly unresolved x:v readable in any worksheet,
  // including a stored formula result (CT_Rst, CT_Sst, ST_Xstring,
  // ECMA-376 Part 1, 18.4.8, 18.4.9 and 18.3.1.96).
  const strings = state.book.sharedStringsPart;
  let stringsChanged = strings !== target.book.sharedStringsPart;
  let storeRevision = old.revision;
  let operations = 0;
  let movement:
    | Extract<HistoryOp, { op: 'insertRows' | 'deleteRows' | 'insertColumns' | 'deleteColumns' }>
    | undefined;
  let sheetOps = 0;
  let resized = false;
  let positions = 0;
  const delta: Touched = {
    sheets: new Map(),
    formats: [],
    visibility: [],
    structure: false,
    stylesRestored: false,
  };
  for (const event of changes) {
    yield undefined;
    const change = event.change;
    if (
      event.owner !== owner ||
      event.fromRevision !== base ||
      event.toRevision !== base + 1 ||
      change.fromRevision !== storeRevision ||
      change.toRevision !== storeRevision + 1 ||
      !change.ops.length
    )
      return null;
    if (strings)
      for (const part of change.parts) {
        yield undefined;
        if (part === strings) stringsChanged = true;
      }
    storeRevision = change.toRevision;
    base = event.toRevision;
    for (const op of change.ops as readonly HistoryOp[]) {
      yield undefined;
      if (++operations > MAX_PENDING_OPS) return null;
      // The store appends these effects. They do not change formula inputs.
      switch (op.op) {
        case 'dropCalcChain':
        case 'setDimension':
        case 'setFullCalcOnLoad':
        case 'setShowHeadings':
          continue;
        case 'restoreStyles':
          delta.stylesRestored = true;
          continue;
      }
      if (!('sheet' in op)) return null;
      const item = sheetByName(state.book, op.sheet);
      if (!item || item.kind !== 'worksheet') return null;
      const ordinal = item.index;
      let sheet = delta.sheets.get(ordinal);
      if (!sheet) {
        sheet = {
          ordinal,
          sheet: state.ids[ordinal]!,
          keys: new Set(),
          ranges: [],
          restored: new Set(),
          refresh: [],
        };
        delta.sheets.set(ordinal, sheet);
      }
      ++sheetOps;
      switch (op.op) {
        case 'insertRows':
        case 'deleteRows':
        case 'insertColumns':
        case 'deleteColumns':
          movement = op;
          delta.structure = true;
          break;
        case 'setCellValue': {
          const at = parseCellRef(op.ref);
          if (!at) return null;
          sheet.keys.add(cellKey(at.row, at.col));
          break;
        }
        case 'clearValues': {
          const box = rangeBounds(op.ref);
          if (!box) return null;
          const [top, left, bottom, right] = box;
          sheet.ranges.push({ top, left, bottom, right });
          break;
        }
        case 'restoreRow': {
          if (!Number.isSafeInteger(op.row) || op.row < 1 || op.row > MAX_ROWS) return null;
          const row = op.row - 1;
          if (!sheet.restored.has(row)) {
            sheet.ranges.push({ top: row, bottom: row, left: 0, right: MAX_COLS - 1 });
            sheet.restored.add(row);
          }
          delta.formats.push(rowArea(sheet.sheet, row));
          delta.visibility.push(rowArea(sheet.sheet, row));
          break;
        }
        // x:xf on a cell and x:col width affect format and width readers
        // (CT_Xf and CT_Col, ECMA-376 Part 1, 18.8.45 and 18.3.1.13).
        case 'setCellFormatIndex':
        case 'applyFormat':
        case 'clearFormats': {
          const box = rangeBounds(op.ref);
          if (!box) return null;
          const [top, left, bottom, right] = box;
          sheet.refresh.push({ top, bottom, left, right });
          delta.formats.push({ sheet: sheet.sheet, top, bottom, left, right });
          break;
        }
        case 'setColumnWidths':
          resized = true;
          for (const { column } of op.columns) {
            yield undefined;
            if (delta.formats.length >= MAX_CHANGED_POSITIONS) return null;
            delta.formats.push(columnArea(sheet.sheet, column - 1));
          }
          break;
        case 'setColumnWidth':
          resized = true;
          delta.formats.push(columnArea(sheet.sheet, op.first - 1, op.last - 1));
          break;
        case 'setRowHeight':
          resized = true;
          delta.visibility.push(rowArea(sheet.sheet, op.first - 1, op.last - 1));
          break;
        case 'setFittedRowHeights':
          resized = true;
          for (const { row } of op.rows) {
            yield undefined;
            if (delta.visibility.length >= MAX_CHANGED_POSITIONS) return null;
            delta.visibility.push(rowArea(sheet.sheet, row - 1));
          }
          break;
        // A sheet may be deleted then recreated with identical names and
        // IDs. Rebuild on sheet list changes and part replacements,
        // including a table or filter operation we have not classified.
        default:
          return null;
      }
    }
  }
  if (base !== revision || storeRevision !== current.revision || operations === 0) return null;
  // A worksheet part must have a single owner when it changes. Check
  // every x:sheet before transferring any cache (CT_Sheet, 18.2.19).
  const seen = new Set<string>();
  for (const { ordinal, id } of old.sheets) {
    yield undefined;
    const part = state.book.sheets[ordinal]?.partName;
    if (part && xmlPartOf(state.pkg, part) !== xmlPartOf(target.pkg, part)) {
      if (!delta.sheets.has(ordinal) || seen.has(part)) return null;
      seen.add(part);
    }
    if (
      id !== current.sheets[ordinal]?.id ||
      state.book.sheets[ordinal]?.partName !== target.book.sheets[ordinal]?.partName
    )
      return null;
  }
  if (movement) {
    // Movement can rewrite a distant x:f or a defined name (CT_CellFormula
    // and CT_DefinedName, ECMA-376 Part 1, 18.3.1.40 and 18.2.5).
    // Only one sheet with no name rewrite takes this path.
    if (sheetOps !== 1) return null;
    const names = markupCandidates(xmlPartOf(state.pkg, state.book.mainPart)?.root, 'definedNames');
    const changed = markupCandidates(
      xmlPartOf(target.pkg, target.book.mainPart)?.root,
      'definedNames'
    );
    if (names.length !== changed.length || names.some((n, i) => n !== changed[i])) return null;
  }
  if (yield* canResolveStyle(old, current)) delta.stylesRestored = true;
  // With fullPrecision off, a displayed number format can change numeric inputs (x:calcPr,
  // CT_CalcPr, ECMA-376 Part 1, 18.2.2). A new size can also hide the digits of an input or show
  // them again (displayed-facts.ts), so no earlier proof of the workbook stays.
  const displayedPrecision = markupCandidates(
    xmlPartOf(target.pkg, target.book.mainPart)?.root,
    'calcPr'
  ).some(
    (el) =>
      attr(el, 'fullPrecision') !== undefined && xsdBoolean(attr(el, 'fullPrecision')) !== true
  );
  if (displayedPrecision && (delta.stylesRestored || resized)) return null;
  if (!advanceNames(old, current, stringsChanged, budget.step)) return null;
  for (const { ordinal } of old.sheets) {
    yield undefined;
    const sheet = delta.sheets.get(ordinal);
    if (!sheet) {
      if (!(yield* advanceSheetReader(old, current, ordinal, new Set(), budget.step))) return null;
      continue;
    }
    const previous = sheetIndexOf(state, ordinal);
    const next = sheetIndexOf(target, ordinal);
    if (!previous || !next || previous.problems.length || next.problems.length) return null;
    if (movement) {
      const rowMove = movement.op === 'insertRows' || movement.op === 'deleteRows';
      const insert = movement.op === 'insertRows' || movement.op === 'insertColumns';
      const start = movement.start - 1;
      const limit = rowMove ? MAX_ROWS : MAX_COLS;
      if (
        !Number.isSafeInteger(start) ||
        start < 0 ||
        !Number.isSafeInteger(movement.count) ||
        movement.count <= 0 ||
        movement.count > limit - start
      )
        return null;
      const box = rowMove
        ? rowArea(sheet.sheet, start, MAX_ROWS - 1)
        : columnArea(sheet.sheet, start, MAX_COLS - 1);
      delta.visibility.push(box);
      delta.formats.push(box);
      for (const key of preparedKeys(old, ordinal, box)) {
        yield undefined;
        if (key === undefined) continue;
        sheet.keys.add(key);
        const point = location(sheet.sheet, key);
        const at = rowMove ? point.row : point.col;
        if (insert || at >= start + movement.count) {
          const moved = at + (insert ? movement.count : -movement.count);
          if (moved >= limit) return null;
          sheet.keys.add(rowMove ? cellKey(moved, point.col) : cellKey(point.row, moved));
        }
        if (sheet.keys.size > MAX_CHANGED_POSITIONS) return null;
      }
      // A reference before the first moved cell can also change.
      index.inArea(sheet.sheet, rowArea(sheet.sheet, 0, MAX_ROWS - 1), budget, (id) => {
        const at = index.formula(id).ref;
        const key = cellKey(at.row, at.col);
        if (previous.cells.get(key)?.el !== next.cells.get(key)?.el) sheet.keys.add(key);
      });
      if (sheet.keys.size > MAX_CHANGED_POSITIONS) return null;
    }
    // A clear cannot introduce a new address. A restored x:row can
    // contain new x:c entries, including cells with implied columns
    // (CT_Row, CT_Cell, 18.3.1.73 and 18.3.1.4).
    for (const box of sheet.ranges) {
      yield undefined;
      for (const key of preparedKeys(old, ordinal, box)) {
        yield undefined;
        if (key !== undefined) sheet.keys.add(key);
        if (positions + sheet.keys.size > MAX_CHANGED_POSITIONS) return null;
      }
    }
    for (const row of sheet.restored) {
      let col = -1;
      for (const cell of next.rows.get(row)?.children ?? []) {
        yield undefined;
        if (cell.type !== 'element' || cell.kind !== 'cell') continue;
        const ref = attr(cell, 'r');
        col = ref === undefined ? col + 1 : (parseCellRef(ref)?.col ?? -1);
        if (col < 0 || col >= MAX_COLS || next.cells.get(cellKey(row, col))?.el !== cell)
          return null;
        sheet.keys.add(cellKey(row, col));
        if (positions + sheet.keys.size > MAX_CHANGED_POSITIONS) return null;
      }
    }
    // A style edit can replace the x:c of a formula without changing its
    // value. Update its source but leave arithmetic readers alone.
    const touched = sheet.refresh.length ? new Set(sheet.keys) : sheet.keys;
    for (const box of sheet.refresh) {
      yield undefined;
      if (box.top === box.bottom && box.left === box.right) touched.add(cellKey(box.top, box.left));
      else {
        // A format can create x:c entries for previously empty positions.
        // Changes to the same range can also remove cells. Visit both
        // sparse indexes, including the rows first created by this edit.
        for (const view of [previous, next]) {
          const rows = indexedCellRows(view, box.top, box.bottom);
          if (!rows) return null;
          for (const cells of rows) {
            yield undefined;
            let lo = 0;
            let hi = cells.length;
            while (lo < hi) {
              const mid = (lo + hi) >>> 1;
              if (cells[mid]!.col < box.left) lo = mid + 1;
              else hi = mid;
            }
            for (let i = lo; i < cells.length; ++i) {
              yield undefined;
              const cell = cells[i]!;
              if (cell.col > box.right) break;
              touched.add(cellKey(cell.row, cell.col));
              if (positions + touched.size > MAX_CHANGED_POSITIONS) return null;
            }
          }
        }
      }
    }
    if (!(yield* advanceSheetReader(old, current, ordinal, touched, budget.step))) return null;
    // A filter key can sit outside the range of a SUBTOTAL. An edit can
    // change which hidden rows have a proven cause. Recheck only readers of
    // affected rows, including those on other sheets. ECMA-376 Part 1,
    // x:autoFilter (CT_AutoFilter, 18.3.1.2) and x:tableParts (CT_TableParts,
    // 18.3.1.95). A filter operation itself still rebuilds the graph above.
    const filters =
      touched.size > 0 &&
      !index.members('visibility', budget).next().done &&
      (markupCandidates(next.root, 'autoFilter').length > 0 ||
        markupCandidates(next.root, 'tableParts').length > 0);
    const checkedRows = new Set<number>();
    positions += touched.size;
    if (positions > MAX_CHANGED_POSITIONS) return null;
    for (const key of touched) {
      yield undefined;
      // Replacing a cell can clear a fitted zero height without a
      // separate row-size op (CT_Row, 18.3.1.73).
      const row = Math.floor(key / MAX_COLS);
      if (!checkedRows.has(row)) {
        checkedRows.add(row);
        const was = previous.rows.get(row);
        const now = next.rows.get(row);
        if (
          filters ||
          (was !== now &&
            (attr(was, 'hidden') !== attr(now, 'hidden') || attr(was, 'ht') !== attr(now, 'ht')))
        ) {
          if (displayedPrecision) return null;
          delta.visibility.push(rowArea(sheet.sheet, row));
        }
      }
      if (attr(previous.cells.get(key)?.el, 's') !== attr(next.cells.get(key)?.el, 's')) {
        // A refresh-only position is already covered by its format
        // range. Only edits of values or rows need an extra point.
        const position = sheet.keys.has(key);
        if (displayedPrecision) sheet.keys.add(key);
        if (position)
          delta.formats.push({
            sheet: sheet.sheet,
            top: row,
            bottom: row,
            left: key % MAX_COLS,
            right: key % MAX_COLS,
          });
      }
    }
  }
  return delta;
}
