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
// Hidden cells: a paste writes the rows and columns that show (`shown-cells.ts`), so a hidden row
// (`x:row/@hidden`, `CT_Row`, 18.3.1.73) can part its rows. The block names each of its rows and
// columns, and a hidden cell between them is not pasted and does not change.
// - A hidden cell that holds data joins as a shown one does: the user can hide earlier rows, and the
//   table still leaves out the data under them. A hidden empty cell ends the column, as a shown one
//   does.
// - Inside one paste, the rows that it left out never end the column, also when they are empty. The
//   grid shows the pasted rows next to each other, so a paste that starts in the table, or joins
//   it, and goes on under a hidden row counts.
// - A row of the table itself can be hidden, because the walk stops at the last row of the table.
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
//   block is a sheet name, its rows and columns, and one byte for each pasted cell, and never a
//   cell value.
//
// Work: no table on the sheet reads no cell. Else one pass over the tables, which the table index
// caps (`MAX_SHEET_TABLES`), at most one read of each pasted cell, which a paste caps at
// `MAX_FORMAT_NEW_CELLS`, and at most `MAX_JOIN_READS` reads of the cells above them.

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
import { stepEntries } from './text-entries.ts';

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

/**
 * The rows and columns that a paste writes, 0-based and ascending, at least one of each. Each row
 * or column between two of them is hidden.
 */
export interface PastedArea {
  readonly rows: readonly number[];
  readonly cols: readonly number[];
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
  { rows, cols }: PastedArea,
  given: (row: number, col: number) => boolean
): PastedBlock | null {
  const { partName, name } = target.entry;
  if (!partName || sheetTables(target.pkg, partName).tables.length === 0) return null;
  const cells = new Uint8Array(rows.length * cols.length);
  for (let i = 0; i < cells.length; i += 1)
    if (given(Math.floor(i / cols.length), i % cols.length)) cells[i] = 1;
  return { rows, cols, sheet: name, from: target.store.revision, given: cells };
}

/** The index of the first item of an ascending list that is at least `v`. */
function indexFrom(list: readonly number[], v: number): number {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid]! < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * The tables of `all` that have pasted data joined to them from below. `given` tells whether the
 * clipboard gave the cell at an offset of the block data, and `holds` whether a cell of the sheet,
 * shown or hidden, holds data after the paste.
 */
export function tablesAbovePaste(
  all: readonly TableInfo[],
  { rows, cols }: PastedArea,
  given: (row: number, col: number) => boolean,
  holds: (row: number, col: number) => boolean
): TableInfo[] {
  const width = cols.length;
  const [bottom, left, right] = [rows.at(-1)!, cols[0]!, cols.at(-1)!];
  const near = all.filter(({ overlaps, range: [first, from, , to] }) => {
    return !overlaps && first <= bottom && from <= right && to >= left;
  });
  if (near.length === 0) return [];
  // Each holds, for each cell of the block, the position in `near`, plus one, of a table; 0 for
  // none. `owner` is the table that holds the cell: the tables share no cell, so it takes at most
  // one write for each. `ended` is the lowest table that ends above the cell and not above the
  // pasted row before it: over the first row, or in the rows that a paste left out.
  const owner = new Uint16Array(rows.length * width);
  const ended = new Uint16Array(rows.length * width);
  near.forEach(({ range: [first, start, last, end] }, i) => {
    const from = indexFrom(cols, start);
    const to = indexFrom(cols, end + 1);
    const under = indexFrom(rows, last + 1);
    for (let r = indexFrom(rows, first); r < under; r += 1)
      owner.fill(i + 1, r * width + from, r * width + to);
    if (under === rows.length) return;
    for (let at = under * width + from; at < under * width + to; at += 1) {
      const other = ended[at]!;
      if (!other || near[other - 1]!.range[2] < last) ended[at] = i + 1;
    }
  });
  const found = new Set<number>();
  let reads = MAX_JOIN_READS;
  // Whether data fills column `col` between the rows `last` and `row`, without them.
  const joined = (col: number, last: number, row: number): boolean => {
    if (row - 1 - last > reads) return false;
    for (let r = row - 1; r > last; r -= 1) {
      reads -= 1;
      if (!holds(r, col)) return false;
    }
    return true;
  };
  for (let c = 0; c < width; c += 1) {
    const col = cols[c]!;
    let above = 0;
    for (let r = 0; r < rows.length; r += 1) {
      const row = rows[r]!;
      const held = owner[r * width + c]!;
      if (held) {
        above = held;
        continue;
      }
      const end = ended[r * width + c]!;
      // The pasted row before this one is in the table or joins it: only rows that the paste left
      // out are between. A table that ends over the block, or is all in those rows, needs data.
      const next = !end || end === above;
      if (end) above = end;
      if (!above || found.has(above)) continue;
      if (!(next || joined(col, near[end - 1]!.range[2], row)) || !holds(row, col)) above = 0;
      else if (given(r, c)) found.add(above);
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
  const sheet = sheetIndex(part);
  const holds = (row: number, col: number): boolean => {
    const el = sheet.cells.get(cellKey(row, col))?.el;
    if (!el) return false;
    const { value, formula } = cellValue(pkg, index, el, false);
    return formula || (value.kind === 'string' ? value.text !== '' : value.kind !== 'empty');
  };
  const given = (row: number, col: number) => block.given[row * block.cols.length + col] === 1;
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
 * are read again, as the redo left them. `stepEntries` calls the store, once, and follows the
 * notes of entered text over the same step.
 */
export function stepPaste(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  step: 'undo' | 'redo'
): TransactResult {
  if (step === 'undo') return stepEntries(edits, store, step);
  const from = store.revision;
  const next = historySteps(store).redo;
  const r = stepEntries(edits, store, step);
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
