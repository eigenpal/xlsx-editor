// The notice of a paste that leaves data below a table. A paste never changes the range of a
// table, so rows pasted under its last row look like records of the table and are not: a formula
// that names the table does not read them. The notice says so. It changes nothing in the workbook,
// and it refuses nothing: a paste below a table can be what the user wants.
//
// ECMA-376 Part 1:
// - `x:table/@ref` (`CT_Table`, `ST_Ref`, 18.5.1.2 and 18.18.62) is the range of the table. It
//   includes the totals row when the table shows one. A cell outside it is not in the table.
// - 18.5 lets an application expand a table when the user types in the row below it. It does not
//   require that, and this editor does not do it.
// - `x:table/@displayName` (18.5.1.2) is the name that formulas use and that the notice shows.
//
// Which data counts: a pasted cell that no table holds, that holds a value or a formula after the
// paste, and that data joins to a table above it: going up its column, each cell holds data until
// the last row of the table. The data between can come from this paste or from an earlier one, so
// a second batch under the first one counts too. One empty cell ends the column, because an empty
// row sets the data apart from the table. The nearest table above counts, so data under a second
// table does not count for the first one. Tables that share a cell have no certain owner
// (`TableInfo.overlaps`), so they do not count.
//
// When: the notice describes the workbook, so it reads the cells after the paste is in the store.
// - Standalone, the clipboard notes the paste after its transaction.
// - Connected (`connected-editor.ts`), a paste only waits at first. The selection of its command
//   carries the block (`carryPaste`), and the session notes it when it applied the receipt
//   (`noteCarriedPaste`). A refused, cancelled, or unmirrored paste is never noted.
//
// - A redo of a noted paste notes it again, whatever the undos and redos between them, because it
//   puts the same data back. The history step of the paste names it (`historySteps`), so a step
//   that a new edit, the history limit, or another workbook dropped is gone with its block. A
//   block is a sheet name, a place, and one byte for each pasted cell, and never a cell value.
//
// Work: no table on the sheet reads no cell. Else one pass over the tables, which the table index
// caps (`MAX_SHEET_TABLES`), at most one read of each pasted cell, which a paste caps at
// `MAX_FORMAT_NEW_CELLS`, and at most `MAX_JOIN_READS` reads of the cells above them.

import type { GridPoint } from '../contracts/index.ts';
import { cellValue } from '../cascade/index.ts';
import {
  cellKey,
  formatCellRef,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type HistorySelection,
  type TransactResult,
  type WorkbookDocumentStore,
} from '../store/index.ts';
import { historySteps } from '../store/store/history-depth.ts';
import { sheetTables, type TableInfo } from '../store/workbook/table-index.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';
import type { CellEditing, EditTarget } from './cell-editing.ts';
import { REANNOUNCE } from './editing-checks.ts';

/** The most cells between the tables and a pasted block that one paste reads. */
export const MAX_JOIN_READS = 4096;

/**
 * The last paste put data below a table, and that data is not in the table.
 *
 * @public
 */
export interface PasteBelowTable {
  /** `x:table/@displayName` of the first such table, in the order of the worksheet. */
  readonly table: string;
  /** The range of that table after the paste, such as `A5:J29`. */
  readonly range: string;
  /** The number of tables with pasted data below them. At least 1. */
  readonly count: number;
}

/** The place and the size of a pasted block. */
export interface PastedArea {
  readonly at: GridPoint;
  readonly rows: number;
  readonly cols: number;
}

/** A pasted block on a sheet that has a table. */
export interface PastedBlock extends PastedArea {
  readonly sheet: string;
  /** The store revision before the paste. */
  readonly from: number;
  /** Row by row: 1 for a cell that the clipboard gave text or a value. */
  readonly given: Uint8Array;
}

/** The block of a paste, or null on a sheet with no table: no such paste gives a notice. */
export function pastedBlock(
  target: EditTarget,
  area: PastedArea,
  given: (row: number, col: number) => boolean
): PastedBlock | null {
  const { partName, name } = target.entry;
  if (!partName || sheetTables(target.pkg, partName).tables.length === 0) return null;
  const cells = new Uint8Array(area.rows * area.cols);
  for (let i = 0; i < cells.length; i += 1)
    if (given(Math.floor(i / area.cols), i % area.cols)) cells[i] = 1;
  return { ...area, sheet: name, from: target.store.revision, given: cells };
}

/**
 * The tables of `all` that have pasted data joined to them from below. `given` tells whether the
 * clipboard gave the cell at an offset of the block data, and `holds` whether a cell of the sheet
 * holds data after the paste.
 */
export function tablesAbovePaste(
  all: readonly TableInfo[],
  { at, rows, cols }: PastedArea,
  given: (row: number, col: number) => boolean,
  holds: (row: number, col: number) => boolean
): TableInfo[] {
  const bottom = at.row + rows - 1;
  const right = at.col + cols - 1;
  const near = all.filter(({ overlaps, range: [first, left, , end] }) => {
    return !overlaps && first <= bottom && left <= right && end >= at.col;
  });
  if (near.length === 0) return [];
  // Each holds the position in `near`, plus one, of a table; 0 for none. The tables share no
  // cell, so `owner` takes at most one write for each cell of the block.
  const owner = new Uint16Array(rows * cols);
  const nearest = new Uint16Array(cols);
  near.forEach(({ range: [first, left, last, end] }, i) => {
    const from = Math.max(left, at.col) - at.col;
    const to = Math.min(end, right) - at.col;
    if (last < at.row) {
      for (let c = from; c <= to; c += 1) {
        const other = nearest[c]!;
        if (!other || near[other - 1]!.range[2] < last) nearest[c] = i + 1;
      }
      return;
    }
    for (let r = Math.max(first, at.row); r <= Math.min(last, bottom); r += 1) {
      const line = (r - at.row) * cols;
      owner.fill(i + 1, line + from, line + to + 1);
    }
  });
  const found = new Set<number>();
  let reads = MAX_JOIN_READS;
  // Whether data fills column `col` from under row `last` to above the block.
  const joined = (col: number, last: number): boolean => {
    if (at.row - 1 - last > reads) return false;
    for (let r = at.row - 1; r > last; r -= 1) {
      reads -= 1;
      if (!holds(r, col)) return false;
    }
    return true;
  };
  for (let c = 0; c < cols; c += 1) {
    let above = nearest[c]!;
    if (above && !found.has(above) && !joined(at.col + c, near[above - 1]!.range[2])) above = 0;
    for (let r = 0; r < rows; r += 1) {
      const held = owner[r * cols + c]!;
      if (held) above = held;
      else if (above && !found.has(above)) {
        if (!holds(at.row + r, at.col + c)) above = 0;
        else if (given(r, c)) found.add(above);
      }
    }
  }
  return near.filter((_, i) => found.has(i + 1));
}

/** What one editor keeps of its last paste below a table. */
interface PasteState {
  /** The notice, and the store revision that it is for: it ends at the next change. */
  shown: {
    readonly store: WorkbookDocumentStore;
    readonly revision: number;
    readonly partName: string;
    readonly notice: PasteBelowTable;
  } | null;
  /** The last notice, to tell a repeated one. */
  last: PasteBelowTable | null;
}

const states = new WeakMap<CellEditing, PasteState>();
/** The notices whose text equals the text of the notice before it: it is announced again. */
const repeated = new WeakSet<PasteBelowTable>();
/** The block of the paste that a history selection belongs to. */
const carried = new WeakMap<HistorySelection, PastedBlock>();
/** The block of each noted paste that a history still holds, by its step (`historySteps`). */
const steps = new WeakMap<HistorySelection, PastedBlock>();

/** Keep `block` with the selection of its command, for a session that applies it later. */
export function carryPaste(selection: HistorySelection, block: PastedBlock | null): void {
  if (block) carried.set(selection, block);
}

/** Note the paste that `selection` carries, once a connected session applied its command. */
export function noteCarriedPaste(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  selection: HistorySelection | null
): void {
  const block = selection && carried.get(selection);
  // The receipt applied the command as the last change of the store.
  notePaste(edits, store, block ? { ...block, from: store.revision - 1 } : null);
}

/**
 * Note a paste that is in `store`: the tables and the cells are read as the paste left them. The
 * next snapshot gives the notice, so call it before the editor publishes the paste.
 */
export function notePaste(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  block: PastedBlock | null
): void {
  const state = states.get(edits);
  if (state) state.shown = null;
  if (!block) return;
  const pkg = store.package;
  const index = workbookIndex(pkg);
  const partName = index ? sheetByName(index, block.sheet)?.partName : undefined;
  const part = xmlPartOf(pkg, partName);
  if (!index || !partName || !part) return;
  const { cells } = sheetIndex(part);
  const holds = (row: number, col: number): boolean => {
    const el = cells.get(cellKey(row, col))?.el;
    if (!el) return false;
    const { value, formula } = cellValue(pkg, index, el, false);
    return formula || (value.kind === 'string' ? value.text !== '' : value.kind !== 'empty');
  };
  const given = (row: number, col: number) => block.given[row * block.cols + col] === 1;
  const found = tablesAbovePaste(sheetTables(pkg, partName).tables, block, given, holds);
  const first = found[0];
  if (!first) return;
  const [top, left, bottom, right] = first.range;
  const start = formatCellRef({ row: top, col: left });
  const end = formatCellRef({ row: bottom, col: right });
  const notice: PasteBelowTable = {
    table: first.displayName,
    range: start === end ? start : `${start}:${end}`,
    count: found.length,
  };
  const last = state?.last;
  const equal =
    last?.table === notice.table && last.range === notice.range && last.count === notice.count;
  if (equal && !repeated.has(last)) repeated.add(notice);
  const { revision } = store;
  states.set(edits, { shown: { store, revision, partName, notice }, last: notice });
  // A paste that changed nothing has no step of its own: the newest one is of another command.
  const step = revision === block.from + 1 ? historySteps(store).undo : undefined;
  if (step) steps.set(step, block);
}

/**
 * Undo or redo a step of `store`. A redo of a paste that gave a notice gives it again: the cells
 * are read again, as the redo left them.
 */
export function stepPaste(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  step: 'undo' | 'redo'
): TransactResult {
  if (step === 'undo') return store.undo();
  const from = store.revision;
  const next = historySteps(store).redo;
  const r = store.redo();
  const block = next && steps.get(next);
  // A listener of the store that changed the workbook in the redo made a later change.
  if (r.ok && block && r.revision <= from + 1) notePaste(edits, store, block);
  return r;
}

/**
 * The notice for the shown sheet, or null. It stays while the user selects cells or shows another
 * sheet and comes back. It ends at the next change of the workbook, also an undo of the paste,
 * and when another workbook opens.
 */
export function pasteBelowTable(
  edits: CellEditing,
  store: WorkbookDocumentStore | undefined,
  partName: string | undefined
): PasteBelowTable | null {
  const state = states.get(edits);
  if (!state) return null;
  const { shown } = state;
  if (!shown) return null;
  // Another workbook, or none: keep nothing of the store before it.
  if (shown.store !== store) states.delete(edits);
  else if (shown.revision !== store.revision) state.shown = null;
  else if (shown.partName === partName) return shown.notice;
  return null;
}

/** The full and the brief text of the notice. */
export function pasteBelowTableText(
  notice: PasteBelowTable,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  const { table, range, count } = notice;
  const text = t('status.pasteBelowTable.text', { table: displayName(table), range });
  const more = count > 1 ? ` ${t('status.pasteBelowTable.more', { count: count - 1 })}` : '';
  return {
    text: `${text}${more}${repeated.has(notice) ? REANNOUNCE : ''}`,
    brief: t('status.pasteBelowTable.short'),
  };
}
