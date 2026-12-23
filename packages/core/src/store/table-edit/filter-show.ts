// The rows of a table that a user can show again, and the records that a filter can show (change
// `workbook-table-editing`, task 2.3).
//
// `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73) does not say why a row is hidden. So no
// filter op shows a row that was hidden when the workbook opened (`filter-baseline.ts`). Two
// consequences have their rule here:
// - `showTableRows` and `showWorksheetFilterRows` show every hidden data row, after a confirmation. Neither
//   decides for a single row, so neither proves anything about the reason of one.
// - The distinct list of a column counts the records that a filter of that column can show. A
//   record that stays hidden for another reason does not count, and neither does a record with a
//   row height of 0 (`x:row/@ht`, `record-height.ts`): no filter changes a height.

import { attr } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import type { OpRejection } from '../store/ops.ts';
import { rowsBetween, type RowRecord, type SheetIndex } from '../workbook/sheet-index.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import type { FilterBaseline } from './filter-baseline.ts';
import { filterKey, isKeyProblem, passes, type ColumnCriterion } from './filter-criteria.ts';
import type { KeyContext } from './sort-keys.ts';
import type { FilterSubject } from './table-op-types.ts';

/**
 * The hidden data rows from `top` to `bottom`, each with the new value `false`, or why they do
 * not show. A row of an outline group (`x:row/@outlineLevel`, 18.3.1.73) refuses all of them: a
 * collapsed group hides its rows, and its state (`@collapsed`) is in another row.
 */
export function shownRows(
  cells: SheetIndex,
  t: FilterSubject,
  { top, bottom }: { readonly top: number; readonly bottom: number }
): Map<number, boolean> | OpRejection {
  const changes = new Map<number, boolean>();
  if (bottom < top) return changes;
  const records = rowsBetween(cells, top, bottom);
  if (!records)
    return {
      code: 'invalid-sheet',
      subject: t.sheetName,
      detail: 'the sheet index is not available',
    };
  for (const { el, row } of records) {
    const hidden = readBoolean(attr(el, 'hidden'));
    if (hidden === null)
      return {
        code: 'table-unverified',
        subject: t.sheetName,
        detail: 'a row visibility flag does not read',
      };
    if (hidden !== true) continue;
    const level = attr(el, 'outlineLevel');
    if (level !== undefined && level.trim() !== '0') {
      const name = `${t.sheetName}!${row + 1}:${row + 1}`;
      return {
        code: 'table-unverified',
        subject: name,
        detail: 'a hidden row is part of an outline group',
        about: { kind: 'outline-group', name },
      };
    }
    changes.set(row, false);
  }
  return changes;
}

/** The cell of `record` in column `col`, by a binary search of its columns. */
export function cellIn(
  record: { readonly cols: Int32Array; readonly byCol: readonly { readonly el: Element }[] },
  col: number
): Element | undefined {
  let lo = 0;
  let hi = record.cols.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = record.cols[mid]!;
    if (c === col) return record.byCol[mid]!.el;
    if (c < col) lo = mid + 1;
    else hi = mid - 1;
  }
  return undefined;
}

/** The most text units and keys that the counts of the other criteria read. */
const MAX_UNITS = 8_000_000;
const MAX_KEYS = 250_000;

/** One criterion of another column of the table. */
interface OtherCriterion {
  readonly col: number;
  readonly c: Extract<ColumnCriterion, { kind: 'values' }>;
}

/**
 * Which records of the table `tablePart` a filter of one column can show: the record is not hidden
 * for another reason, its row has a height, and it passes each criterion of the other columns. A criterion that does not
 * decide a record makes `known` false, and then no count holds: a filter op would be refused.
 */
export class ShowableRecords {
  #units = MAX_UNITS;
  #keys = MAX_KEYS;
  /** Whether every count so far holds. */
  known: boolean;
  /** Whether a record with no `x:row` shows: it is blank in every column. */
  readonly missing: boolean;
  readonly #others: readonly OtherCriterion[];
  readonly #ctx: KeyContext;
  readonly #owns: (row: Element) => boolean;
  readonly #flat: (row: Element | undefined) => boolean;

  constructor(
    others: readonly OtherCriterion[] | undefined,
    ctx: KeyContext,
    tablePart: string,
    baseline: FilterBaseline | undefined,
    flat: (row: Element | undefined) => boolean
  ) {
    this.known = others !== undefined;
    this.#others = others ?? [];
    this.#ctx = ctx;
    this.#owns = (row) => baseline?.owner(row) === tablePart;
    this.#flat = flat;
    this.missing = this.#others.every(({ c }) => c.blank) && !flat(undefined);
  }

  /** Whether a filter of the column can show `record`. */
  shows(record: RowRecord): boolean {
    if (!this.known) return false;
    const hidden = readBoolean(attr(record.el, 'hidden'));
    if (hidden === null) return this.#unknown();
    let shows = (!hidden || this.#owns(record.el)) && !this.#flat(record.el);
    for (const { col, c } of this.#others) {
      const key = filterKey(cellIn(record, col), this.#ctx);
      if (--this.#keys < 0 || isKeyProblem(key)) return this.#unknown();
      if (key.kind === 'text' && (this.#units -= key.text.length) < 0) return this.#unknown();
      const passed = passes(c, key);
      if (passed === undefined) return this.#unknown();
      if (!passed) shows = false;
    }
    return shows;
  }

  #unknown(): false {
    this.known = false;
    return false;
  }
}
