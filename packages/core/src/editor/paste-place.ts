// The cells that a paste writes, for the clipboard (`clipboard.ts`).
//
// One copied cell, or a plain text of one cell, fills each shown cell of a larger selection. A
// relative reference in a formula (`x:f`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) moves by the
// offset of each target cell from the source. The number of shown cells is bounded before any
// list of them is built, and one refused cell refuses the whole paste. A pending cut of one cell
// moves that cell, so it never fills. Formula text from outside has no source cell to move from,
// so it is refused for more than one cell (`paste-formula-fill`), never repeated or written once.
import type { GridRange } from '../contracts/index.ts';
import { MAX_FORMAT_NEW_CELLS, type HistorySelection, type SheetIndex } from '../store/index.ts';
import type { RunHistory } from './cell-editing.ts';
import type { EditRefusal } from './cell-input.ts';
import { carryPaste, type PastedBlock } from './paste-below-table.ts';
import { boxOfRange } from './selection-ranges.ts';
import type { Merges } from './selection.ts';
import { anyShown, runsOfList, shownCount, shownLines, type ShownRange } from './shown-cells.ts';

/**
 * The most formula characters that one fill moves: the length of the copied formula times the
 * cells. Each cell reads and checks its own formula, so a long formula in many cells would block
 * the page. A formula of 256 characters still fills `MAX_FORMAT_NEW_CELLS` cells.
 */
export const MAX_FILL_FORMULA_TEXT = 4_194_304;

/** The cells that a paste writes: its rows and columns, and the range from the first to the last. */
export interface Place {
  readonly range: GridRange;
  readonly rows: readonly number[];
  readonly cols: readonly number[];
  /** The target sheet before the paste. */
  readonly sheet: SheetIndex;
  /** One source cell goes to each of the cells, of which there are several. */
  readonly fill: boolean;
  /** The paste covers the selection, and hidden cells of the selection stay as they are. */
  readonly skipped: boolean;
}

/** Whether a range holds more than one cell. */
export const severalCells = ({ start, end }: GridRange): boolean =>
  start.row !== end.row || start.col !== end.col;

/** Whether the shown cells of a range meet a merged range. A merge in hidden lines alone does not. */
export function meetsMerge(merges: Merges, sheet: SheetIndex, { start, end }: GridRange): boolean {
  return merges.some(
    (m) =>
      anyShown(sheet, 'col', Math.max(m.firstCol, start.col), Math.min(m.lastCol, end.col)) &&
      anyShown(sheet, 'row', Math.max(m.firstRow, start.row), Math.min(m.lastRow, end.row))
  );
}

/**
 * The shown cells of the selected range, which a paste of one cell fills, or why it is refused.
 * The counts come from the stored rows and columns, so a whole column is refused before a walk.
 */
export function fillPlace(
  sheet: SheetIndex,
  { start, end }: GridRange,
  merges: Merges
): Place | { refusal: EditRefusal } {
  const rowCount = shownCount(sheet, 'row', start.row, end.row);
  const colCount = shownCount(sheet, 'col', start.col, end.col);
  const count = rowCount * colCount;
  if (count === 0) return { refusal: { code: 'hidden-cells' } };
  if (count > MAX_FORMAT_NEW_CELLS) return { refusal: { code: 'range-too-large' } };
  const rows = shownLines(sheet, 'row', start.row, end.row, rowCount)!;
  const cols = shownLines(sheet, 'col', start.col, end.col, colCount)!;
  const range = {
    start: { row: rows[0]!, col: cols[0]! },
    end: { row: rows.at(-1)!, col: cols.at(-1)! },
  };
  if (meetsMerge(merges, sheet, range)) return { refusal: { code: 'merged-range' } };
  const all = (end.row - start.row + 1) * (end.col - start.col + 1);
  return { range, rows, cols, sheet, fill: count > 1, skipped: count < all };
}

/**
 * The history of a paste: a redo selects the pasted range, as the paste does, and an undo
 * selects the selection before the paste. The selection after carries `block` to a connected
 * session, which applies the paste later.
 */
export function pastedHistory(
  sheet: string,
  range: GridRange,
  block: PastedBlock | null = null
): RunHistory {
  const { start, end } = range;
  return {
    sheet,
    after: () => {
      const box = boxOfRange(range);
      const after: HistorySelection = {
        sheet,
        range: box,
        active: start,
        anchor: start,
        focus: end,
      };
      carryPaste(after, block);
      return after;
    },
  };
}

/** The cells of `rows` and `cols`, both ascending, as one part of a sheet. */
export const product = (rows: readonly number[], cols: readonly number[]): ShownRange => ({
  rows: runsOfList(rows),
  cols: runsOfList(cols),
  anchors: [],
});
