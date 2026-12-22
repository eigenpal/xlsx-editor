// The notice for a value that replaced a formula in a calculated column of a table. The cell looks
// like its neighbors after the edit, but it no longer follows its inputs, so the status strip says
// what changed and that Undo restores the formula. The override stays as the user entered it: the
// notice changes no cell, no table part, and no undo step.
//
// ECMA-376 Part 1:
// - `x:calculatedColumnFormula` (`CT_TableFormula`, 18.5.1.1) stores "the formula that is used to
//   perform the calculation for each cell in this column". A column with this element
//   (`x:tableColumn`, `CT_TableColumn`, 18.5.1.3) is a calculated column. A column whose cells hold
//   formulas without it is not.
// - The formula of a cell is `x:c/x:f` (`CT_Cell`, 18.3.1.4; `CT_CellFormula`, 18.3.1.40). A cell
//   that holds only `x:v` or `x:is` is a constant, so no calculation changes it.
// - `x:table/@ref`, `@headerRowCount` and `@totalsRowCount` (`CT_Table`, 18.5.1.2) give the data
//   rows. The header row and the totals row are not cells of the calculated column.
//
// When it shows. The editor compares the two revisions of a committed store change, so a refused
// edit gives no notice, and a connected edit gives one only after the writer confirms it. A typed
// value, a pasted value and a host write count alike. A replaced exception formula counts too: the
// text says "a formula", never "the column formula". A cell that held a constant before the edit
// gives no notice, nor does a cleared cell, which shows as empty, or a new formula, which still
// calculates. The notice shows on the sheet of the cells until the next change of the workbook. So
// while it shows, the next undo step is the edit that it names. A redo of the edit shows it again.
//
// Not covered: cells that two tables claim, because their column is not certain; a table list
// inside `mc:AlternateContent`, which the table index does not read; and a transaction that also
// moves cells, such as a row insertion, because a reference then names another cell before it.
//
// Work. It looks up only the cells that the ops write, each once in each revision. It reads the
// table index only when one of them held a formula, and finds a column by a binary search. It never
// scans a column, a table or a sheet, and never evaluates a formula. For a redo, it keeps eight
// bytes for each replaced cell while the store keeps the history entry, and frees them with it.

import {
  cellKey,
  cellMayHoldFormula,
  child,
  formatCellRef,
  keyAddress,
  parseCellRef,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type StoreChange,
  type WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../store/index.ts';
import { historyDepth } from '../store/store/history-depth.ts';
import { sheetTables, type SheetTables } from '../store/workbook/table-index.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';

/**
 * Values that the last change wrote over formulas in calculated columns of tables on the shown
 * sheet. Each snapshot can give a new object with the same values: compare the fields.
 *
 * @public
 */
export interface FormulaReplacement {
  /** The number of cells whose formula a value replaced. At least 1. */
  readonly count: number;
  /** The first of those cells in the order of the edit, such as `D2`. */
  readonly ref: string;
  /** The name of the table column that holds that cell (`x:tableColumn/@name`). */
  readonly column: string;
  /**
   * Whether one undo restores the formulas now. False in view mode, while an open cell edit has
   * changed text, and when the change is not in the undo history. In a connected session, also false
   * while it is offline or connects, while an edit waits for the writer, and after the session lost
   * its access or its revision.
   */
  readonly canUndo: boolean;
}

/** The replaced formulas of one sheet. */
interface SheetReplacement {
  /** The `cellKey` of each cell, in the order of the edit. */
  readonly cells: Float64Array;
  readonly column: string;
}

/** The replaced formulas of one change, by worksheet part name. */
type Replaced = ReadonlyMap<string, SheetReplacement>;

/**
 * The ops that move no cell, change no table, and add, name, move or delete no sheet, so each
 * reference of the transaction names one cell in both revisions. A transaction with another op
 * gives no notice.
 */
const IN_PLACE: ReadonlySet<string> = new Set<WorkbookOp['op']>([
  'setCellValue',
  'clearValues',
  'applyFormat',
  'clearFormats',
  'setCellFormatIndex',
  'mergeCells',
  'unmergeCells',
  'setColumnWidth',
  'setColumnWidths',
  'setRowHeight',
  'setFittedRowHeights',
  'setShowHeadings',
  'setDimension',
  'setFullCalcOnLoad',
  'dropCalcChain',
]);

/** The data rows of one calculated column. */
interface ColumnArea {
  readonly top: number;
  readonly bottom: number;
  readonly name: string;
}

/** The calculated columns of a table index, by sheet column, each list in row order. */
const areaCache = new WeakMap<SheetTables, ReadonlyMap<number, readonly ColumnArea[]>>();

function columnAreas(tables: SheetTables): ReadonlyMap<number, readonly ColumnArea[]> {
  const kept = areaCache.get(tables);
  if (kept) return kept;
  const areas = new Map<number, ColumnArea[]>();
  for (const table of tables.tables) {
    if (table.overlaps || !table.dataRows) continue;
    const [top, bottom] = table.dataRows;
    for (const column of table.columns) {
      if (!column.calculatedFormula) continue;
      const list = areas.get(column.col);
      if (list) list.push({ top, bottom, name: column.name });
      else areas.set(column.col, [{ top, bottom, name: column.name }]);
    }
  }
  // The tables share no cell (`overlaps`), so the areas of one column are disjoint.
  for (const list of areas.values()) list.sort((a, b) => a.top - b.top);
  areaCache.set(tables, areas);
  return areas;
}

/** The calculated column that holds a cell, or undefined. */
function areaAt(list: readonly ColumnArea[] | undefined, row: number): ColumnArea | undefined {
  let low = 0;
  let high = (list?.length ?? 0) - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const area = list![mid]!;
    if (row < area.top) high = mid - 1;
    else if (row > area.bottom) low = mid + 1;
    else return area;
  }
  return undefined;
}

/** The cells of `cells` (`cellKey`) whose formula in `before` is a value in `after`, or undefined for none. */
function replacedIn(
  before: XlsxPackage,
  after: XlsxPackage,
  partName: string,
  cells: Iterable<number>
): SheetReplacement | undefined {
  const [old, now] = [xmlPartOf(before, partName), xmlPartOf(after, partName)];
  if (!old || !now || old === now) return undefined;
  const [was, is] = [sheetIndex(old).cells, sheetIndex(now).cells];
  let areas: ReadonlyMap<number, readonly ColumnArea[]> | undefined;
  let column: string | undefined;
  const found: number[] = [];
  for (const key of cells) {
    const from = was.get(key)?.el;
    if (!from || !cellMayHoldFormula(from)) continue;
    const to = is.get(key)?.el;
    if (!to || cellMayHoldFormula(to) || !(child(to, 'x:v') ?? child(to, 'x:is'))) continue;
    areas ??= columnAreas(sheetTables(before, partName));
    const { row, col } = keyAddress(key);
    const area = areaAt(areas.get(col), row);
    if (!area) continue;
    column ??= area.name;
    found.push(key);
  }
  return column === undefined ? undefined : { cells: Float64Array.from(found), column };
}

/** The formulas that the values of `ops` replaced, or null for none. */
function replacedBy(
  before: XlsxPackage,
  after: XlsxPackage,
  ops: StoreChange['ops']
): Replaced | null {
  const index = workbookIndex(before);
  if (!index || !ops.every((op) => IN_PLACE.has(op.op))) return null;
  // The written cells of each worksheet part, each once, in the order of the ops. The ops can
  // spell one sheet in more than one way, because a sheet name matches without case.
  const written = new Map<string, Set<number>>();
  const bySpelling = new Map<string, Set<number> | undefined>();
  for (const op of ops) {
    if (op.op !== 'setCellValue' || op.value.type === 'empty' || op.value.type === 'formula')
      continue;
    const at = parseCellRef(op.ref);
    if (!at) continue;
    if (!bySpelling.has(op.sheet)) {
      const partName = sheetByName(index, op.sheet)?.partName;
      const cells = partName === undefined ? undefined : (written.get(partName) ?? new Set());
      if (partName !== undefined && cells) written.set(partName, cells);
      bySpelling.set(op.sheet, cells);
    }
    bySpelling.get(op.sheet)?.add(cellKey(at.row, at.col));
  }
  const out = new Map<string, SheetReplacement>();
  for (const [partName, cells] of written) {
    const found = replacedIn(before, after, partName, cells);
    if (found) out.set(partName, found);
  }
  return out.size > 0 ? out : null;
}

/** The formulas that a redo replaced again: `past` checked against both revisions. */
function replacedAgain(before: XlsxPackage, after: XlsxPackage, past: Replaced): Replaced | null {
  const out = new Map<string, SheetReplacement>();
  for (const [partName, { cells }] of past) {
    const found = replacedIn(before, after, partName, cells);
    if (found) out.set(partName, found);
  }
  return out.size > 0 ? out : null;
}

/**
 * The replaced formulas of an open workbook. It follows each change of the store and keeps the
 * replaced cells of a history entry by the identity of that entry, so a redo names them again,
 * also after a step that published no change. It holds them weakly: they go when the store drops
 * the entry. @internal
 */
export class FormulaReplacements {
  /** What the last change replaced. */
  #last: Replaced | null = null;
  readonly #byEntry = new WeakMap<object, Replaced>();

  /** Follow `change`, which made the package of `store` from `before`. */
  follow(before: XlsxPackage, store: WorkbookDocumentStore, change: StoreChange): void {
    const after = store.package;
    this.#last = null;
    if (change.origin === 'undo') return;
    // The change is the newest undo entry now, or has none.
    const { newest } = historyDepth(store);
    if (change.origin === 'redo') {
      const past = newest && this.#byEntry.get(newest);
      if (past) this.#last = replacedAgain(before, after, past);
      return;
    }
    this.#last = replacedBy(before, after, change.ops);
    if (newest && this.#last) this.#byEntry.set(newest, this.#last);
  }

  /** The notice for the worksheet part `partName`, or null. */
  notice(partName: string | undefined, canUndo: boolean): FormulaReplacement | null {
    const found = partName === undefined ? undefined : this.#last?.get(partName);
    if (!found) return null;
    return {
      count: found.cells.length,
      ref: formatCellRef(keyAddress(found.cells[0]!)),
      column: found.column,
      canUndo,
    };
  }
}

/**
 * The sentences of the full text of the notice, and its brief text. The sentence about Undo comes
 * and goes while the notice shows (`canUndo`), so it is a sentence of its own. The column name
 * comes from the file. @internal
 */
export function formulaReplacementText(
  notice: FormulaReplacement,
  t: EditorTranslate
): { readonly sentences: readonly string[]; readonly brief: string } {
  const { count, ref: cell } = notice;
  const column = displayName(notice.column);
  const main = t(`status.formulaReplaced.${count === 1 ? 'one' : 'many'}`, { count, cell, column });
  return {
    sentences: notice.canUndo ? [main, t('status.formulaReplaced.undo', { count })] : [main],
    brief: t('status.formulaReplaced.short', { count }),
  };
}
