// What the editor says about new rows of a list with a worksheet filter (`x:autoFilter`,
// `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). `filter-row-notices.ts` makes both notices.

import type { TableRange } from '../store/workbook/table-types.ts';
import type { EditRefusal, RecordGuide } from './cell-input.ts';

/**
 * The steps that add a record which the store refused, until they are done.
 *
 * @public
 */
export interface InsertSteps {
  /**
   * The next step: `change` the cell that refuses the row, `insert` the row again, or `fill` the
   * cells that were emptied for it. `check` comes when no cell waits for its formula, and a total of
   * the workbook counts the amount of the row never or more than once. It also comes, with no
   * `totals`, when the steps had no certain formula for a cell, and the entered one does not show that
   * it counts the row.
   */
  readonly step: 'change' | 'insert' | 'fill' | 'check';
  /** The sheet of the filter. */
  readonly sheet: string;
  /** The row number of the new record. */
  readonly row: number;
  /**
   * For `check`: the record is not new. The totals counted it one time, until a change of a key,
   * such as the date of this record or of the one with its total.
   */
  readonly changed?: true;
  /**
   * For `change`, the cell that refuses the row, or none when a defined name does. For `insert`, the
   * cells that are empty now. For `fill`, the cells that need their formula next. For `check`, the
   * cells with the wrong total, or none when only the totals of the list are wrong. With no `totals`,
   * the cells whose result the user must check.
   */
  readonly cells: readonly string[];
  /**
   * For `fill`, the emptied cells that come after `cells`, because they add them or need another
   * step first.
   */
  readonly later?: readonly string[];
  /** For `fill`, the cells of `cells` that hold the noted formula, with its old row numbers. */
  readonly old?: readonly string[];
  /**
   * The last refusal of the insert. For `change`, its `unchangeable` says that this step is not
   * possible. Absent for `check`.
   */
  readonly refusal?: EditRefusal;
  /**
   * For `fill` and `check`: `cells` add a column of totals, such as the total of each day, and this
   * says how that column counts the new row. Without it, the editor makes no promise that a formula
   * over such totals counts the row.
   */
  readonly totals?: RowTotals;
  /**
   * For `change` with `refusal.unchangeable`: the cells that were emptied for the row. They need their
   * formulas again, because the row cannot go in. The named cell is one of them when the new row
   * cannot take a value that its formula needs.
   */
  readonly restore?: readonly string[];
  /**
   * For `fill`, the formulas that fit each cell of `cells`, with the row numbers after the insert.
   * The result of `closing` leaves out the amount of the new row, and the result of `opening`
   * counts it. The file does not show which one the cell needs: a closing balance of a month needs
   * `opening` for a late payment. `balance` is the cell that `opening` links to, while it is empty.
   * Absent when the cells need different formulas, or when a cleared formula gives no such answer:
   * `cellFormulas` then holds what is known for each cell.
   */
  readonly formulas?: {
    readonly closing: string;
    readonly opening: string;
    readonly balance?: string;
  };
  /**
   * For `fill` with no `formulas`: the formulas of each cell, in the order of `cells`. A cell is
   * absent when its formula gives no certain text, such as an array formula. Do not ask the user to
   * enter the old text of such a cell: each row number from `row` on is one higher now.
   */
  readonly cellFormulas?: readonly CellFormulas[];
}

/**
 * How a column of totals counts the amount of a new row. A total that adds this column has the
 * amount one time only when `state` is `once`.
 *
 * - `input`: the cells of the new row in `cells` are empty. Fill them first.
 * - `missing`: no total of the column counts the row. Enter `formula` in `own`. With no `formula`,
 *   `own` holds the right total, and the cells of the notice do not add it yet.
 * - `once`: the totals in `cells` count it one time.
 * - `twice`: the totals in `cells` count it more than once. Only one of them can keep it.
 * - `unclear`: the editor cannot tell.
 *
 * @public
 */
export interface RowTotals {
  readonly state: 'input' | 'missing' | 'once' | 'twice' | 'unclear';
  /** The cell of the new row in the column of the totals. */
  readonly own: string;
  readonly cells: readonly string[];
  readonly formula?: string;
}

/**
 * What to enter in one cell that was emptied for a new record. Each formula has the row numbers
 * after the insert.
 *
 * - `closing` and `opening`: as in `InsertSteps.formulas`. The user decides.
 * - `opening` alone: there is no choice. The new row is inside the ranges of the old formula, or the
 *   totals that it adds count the row already.
 * - `closing` alone: another total counts the row already, so this one must leave it out.
 * - `conditional`: the formula takes only the rows that meet a condition, such as the same date. So
 *   `opening` counts the new row only when that row meets it.
 * - `moved` alone: the old formula with its new row numbers. It can leave out the new row, and its
 *   text does not show whether it must count it. After the user enters it, `check` comes with no
 *   `totals` while the formula does not take the new row.
 *
 * @public
 */
export interface CellFormulas {
  readonly cell: string;
  readonly closing?: string;
  readonly opening?: string;
  readonly moved?: string;
  /** The cell that `opening` links to, while it is empty. */
  readonly balance?: string;
  readonly conditional?: true;
  /**
   * The cell holds the total of some records of the list, such as the ones of one day. So ask
   * whether the new row belongs to them.
   */
  readonly group?: true;
}

/**
 * New rows directly below a worksheet filter, which does not include them.
 *
 * @public
 */
export interface RowsBelowFilter extends RecordGuide {
  /** The number of the first of these rows, directly below the last record. */
  readonly first: number;
  /** The number of the last of these rows. */
  readonly last: number;
  /** The editor stopped reading at `last`, so the rows below it can hold more entries. */
  readonly more?: true;
  /**
   * The numbers of these rows whose formula can be a total of other rows, in order. Such a row is
   * no record if it is one. A row that is clearly a subtotal at the end is not in `last`.
   */
  readonly unclear?: readonly number[];
  /** The range of the filter, such as `A1:D5`. */
  readonly range: string;
}

/** What a row edit of a filtered list waits for (`filter-row-guard.ts`). */
export interface Waiting {
  /** The new row of an empty cell is in. */
  readonly inserted: boolean;
  /** The new row of the steps goes into this list. */
  readonly isOwnList: boolean;
  /** The filter of the edited sheet. */
  readonly range: TableRange;
  /** The empty cells of the steps, with the 0-based row of each one on the edited sheet. */
  readonly empty: readonly { readonly name: string; readonly row: number | undefined }[];
  /** Why the new row cannot go in at all, or undefined. */
  readonly blocked: EditRefusal | undefined;
  /** Show closed steps again. */
  readonly reopen: () => void;
}
