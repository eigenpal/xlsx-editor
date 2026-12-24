// What is left to do after a new row of a filtered list is in (`filter-row-notices.ts`).
//
// The steps of a refused insert ask for the formulas of the cells that the user cleared. A formula
// such as `Report!B2=SUM(Bank!D2:D6)` can add the totals of a list. The text of that formula takes the
// new row, but the amount counts only when a total in column D takes it (`filter-row-counts.ts`). So
// the steps have an order (`fillStep`):
//
// 1. The cleared totals of the list, such as the total of a day. The user decides for each one.
// 2. The cells that add them. The editor counts the row through the formulas that the workbook holds
//    now. Counted once, it gives the formula. Not counted, it first gives the formula of the new row.
//    Counted twice, it says which totals count it.
//
// The user can also do this in another order, or enter an amount later, and an accepted insert asks
// nothing. So each new row stays noted, and the notice comes back while a total of the workbook
// counts its amount never or more than once (`checkStep`). A total that the user filled with the
// answer that leaves the row out does not count (`AddedRow.left`).
//
// A check needs an amount in the new row. It gives no notice when the text of a formula leaves a
// doubt, because then nothing shows that a total is wrong. One case is different: the steps gave no
// certain formula for a cleared cell, and the entered one does not show the new row
// (`AddedRow.review`). The notice then stays until that formula takes the row or the user closes it.
//
// Work: `fillStep` reads the cleared cells and the columns that they take. `checkStep` first reads the
// formulas near the new row. Only for a list with totals it reads the formulas of the workbook, once
// for each revision of a sheet.

import type { RowTotals } from './filter-row-model.ts';
import {
  columnTaken,
  countRow,
  groupColumns,
  isFilled,
  ownTotal,
  readsCells,
  takesFrom,
  takesRow,
  textAt,
  totalColumn,
  totalsOver,
  type CountedList,
  type PlacedText,
  type TotalColumn,
} from './filter-row-counts.ts';
import { child, formatCellRef, sheetIndex, textOf } from '../store/index.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import { withoutRow, type AgainForms } from './insert-formulas.ts';
import { withRow } from './insert-sums.ts';

/** How the column of the totals counts the new row. All rows and columns are 0-based. */
export interface TotalsStep {
  readonly state: RowTotals['state'];
  readonly col: number;
  /** For `input`, the columns of the new row to fill first. */
  readonly inputs?: readonly number[];
  /** The row of `inputs`, when it is another one. */
  readonly inputRow?: number;
  /** For `once` and `twice`, the rows of the totals that count it. */
  readonly rows?: readonly number[];
  /** For `missing`, the formula of the new row in `col`, without the `=`. */
  readonly formula?: string;
}

/** A cleared cell with no formula yet. */
export interface OpenCell extends PlacedText {
  readonly again?: AgainForms;
  /** It is a record of the list, so it can be one of the totals. */
  readonly inList: boolean;
}

export interface FillStep<T> {
  /** The cells of this step. */
  readonly cells: readonly T[];
  /** The cells of the next ones. */
  readonly later: readonly T[];
  readonly totals?: TotalsStep;
  /** The formulas of `cells`, when they are not the ones that the insert gave. */
  readonly forms?: AgainForms;
  /** The cells that hold the total of some records (`AgainForms.group`). */
  readonly groups?: readonly T[];
}

/** What a column says about a formula that takes the new row there, or undefined with nothing to say. */
function stateOf(
  list: CountedList,
  row: number,
  col: number,
  at: PlacedText,
  column: TotalColumn
): TotalsStep | undefined {
  const { part } = list;
  const { kind, amounts, keys, unclear } = column;
  const filled = isFilled(part, row, col);
  const missing = (): TotalsStep => {
    const formula = ownTotal(list, row, col, column);
    return formula === undefined
      ? { state: 'input', col, inputs: [col] }
      : { state: 'missing', col, formula };
  };
  if (kind === 'record') return filled ? undefined : missing();
  if (kind !== 'group') return filled ? undefined : { state: 'input', col, inputs: [col] };
  if (unclear !== undefined) return { state: 'unclear', col };
  const blank = [...keys].filter((c) => !isFilled(part, row, c));
  if (blank.length > 0) {
    const cols = [...amounts.keys()];
    if (cols.length === 1 && !isFilled(part, row, cols[0]!)) blank.push(cols[0]!);
    return { state: 'input', col, inputs: blank.sort((a, b) => a - b) };
  }
  const { column: all, texts } = countRow(list, row, col, column, [at]);
  const [times] = texts;
  if (times === undefined) return { state: 'unclear', col };
  if (times === 0) return missing();
  return { state: times === 1 ? 'once' : 'twice', col, rows: all.rows };
}

const sameForms = (a: AgainForms | undefined, b: AgainForms | undefined) =>
  a?.closing === b?.closing && a?.opening === b?.opening;

/** The next step for the cleared cells `open`, for the new row `row` of `list`. */
export function fillStep<T extends OpenCell>(
  list: CountedList,
  row: number,
  open: readonly T[]
): FillStep<T> {
  const taken = new Map<T, number | undefined>();
  for (const cell of open) {
    const text = cell.again?.opening ?? cell.again?.moved;
    taken.set(cell, text === undefined ? undefined : columnTaken(list, { ...cell, text }, row));
  }
  // A cell that adds a cleared total has no certain answer yet.
  const waits = (cell: T) =>
    open.some((c) => c !== cell && c.inList && c.col === taken.get(cell) && !waitsFor(c, cell));
  const waitsFor = (cell: T, on: T) => on.inList && on.col === taken.get(cell);
  const ready = open.filter((cell) => !waits(cell));
  const active = ready.length > 0 ? ready : open;
  const withTotals = active.flatMap((cell) => {
    const col = taken.get(cell);
    const text = cell.again?.opening;
    if (col === undefined || text === undefined || cell.again?.balance !== undefined) return [];
    const column = totalColumn(list, col);
    if (column.kind === 'typed' || column.kind === 'running') return [];
    const at = { ...cell, text };
    const totals = stateOf(list, row, col, at, column);
    return totals ? [{ cell, column, totals }] : [];
  });
  const plain = active.filter((cell) => !withTotals.some((t) => t.cell === cell));
  const [only] = plain;
  if (only) {
    const counted = plain.length === 1 ? countedElsewhere(list, row, only) : undefined;
    const groups = plain.filter((cell) => isGroup(list, row, cell, taken.get(cell)));
    return { cells: plain, later: open.filter((c) => !plain.includes(c)), groups, ...counted };
  }
  const [first] = withTotals;
  if (!first) return { cells: open, later: [] };
  const { column, totals } = first;
  const own = first.cell.again!;
  const cells = withTotals
    .filter((t) => t.totals.col === totals.col && sameForms(t.cell.again, own))
    .map((t) => t.cell);
  const later = open.filter((c) => !cells.includes(c));
  if (totals.state !== 'once' || own.closing === undefined) return { cells, later, totals };
  // A total that already counts the row is in the result of both formulas.
  const at = { ...first.cell, text: own.closing };
  const [closing] = countRow(list, row, totals.col, column, [at]).texts;
  if (closing === 0) return { cells, later, totals };
  const opening = own.ofTotals && closing === 1 ? own.closing : own.opening!;
  return { cells, later, totals, forms: { opening } };
}

/** Whether a cleared cell of the list adds some records, and is no balance that each record continues. */
function isGroup(
  { range }: CountedList,
  row: number,
  { again, inList, host, ...at }: OpenCell,
  takes: number | undefined
): boolean {
  if (!inList || again?.closing === undefined || takes === undefined || takes === at.col)
    return false;
  const [opening, closing] = [again.opening!, again.closing].map((text) =>
    takesFrom({ ...at, host, text }, host)
  );
  // A range with one fixed end is a balance.
  return !opening?.moves && (closing?.top ?? row) > range[0];
}

/**
 * The answer for the last cleared total of a column, when another total counts the new row already.
 * A second one would add the amount twice.
 */
function countedElsewhere(list: CountedList, row: number, cell: OpenCell) {
  const { again, inList, col } = cell;
  if (!inList || again?.closing === undefined || again.conditional || again.balance !== undefined)
    return undefined;
  const column = totalColumn(list, col);
  if (column.kind !== 'group' || column.unclear !== undefined) return undefined;
  const { times, rows } = countRow(list, row, col, column, []).column;
  if (times !== 1 || rows.includes(cell.row)) return undefined;
  return { totals: { state: 'once', col, rows } as const, forms: { closing: again.closing } };
}

/** A new row of a list. */
export interface AddedRow {
  readonly row: number;
  /** The cells that the user filled with the answer that leaves the row out. */
  readonly left: readonly CellPlace[];
  /** The cells whose new formula takes the row in a column with no totals. */
  readonly asked: readonly (CellPlace & { readonly takes: number })[];
  /** It is no new row. A change of a key took it out of its total (`filter-row-changed.ts`). */
  readonly changed?: true;
  /**
   * The cells that the user filled when the steps had no certain formula. Each one stays while its
   * formula does not show that it takes the row (`takesRow`).
   */
  readonly review: readonly CellPlace[];
}

export interface CellPlace {
  readonly partName: string;
  readonly row: number;
  readonly col: number;
}

/** A total of the workbook that does not count the new row one time. */
export interface CheckStep {
  readonly row: number;
  /** The cells that add the column. */
  readonly cells: readonly PlacedText[];
  /** Absent when the formulas of `cells` do not show that they count the row (`AddedRow.review`). */
  readonly totals?: TotalsStep;
  /** A sum of single cells with the total of the new row, for the first of `cells`. */
  readonly opening?: string;
  /** For `twice`, the formulas that leave the row out of a total. */
  readonly without?: readonly PlacedText[];
}

/** Whether the new row holds an amount in one of the columns `cols`, or in any other than `not`. */
function holdsAmount(
  { part, range }: CountedList,
  row: number,
  cols: ReadonlySet<number> | undefined,
  not?: number
): boolean {
  for (const { byCol } of rowsBetween(sheetIndex(part), row, row) ?? [])
    for (const { col, el } of byCol) {
      if (cols ? !cols.has(col) : col === not || col < range[1] || col > range[3]) continue;
      const type = el.attrs.find((a) => a.ns === '' && a.local === 't')?.value ?? 'n';
      if (child(el, 'x:f') || (type === 'n' && textOf(child(el, 'x:v')) !== '')) return true;
    }
  return false;
}

/**
 * What the formula `at` of a cleared cell does with the new row: `left` when the user chose the answer
 * that leaves the row out, or the column where it takes the row. Undefined when nothing is left to
 * check, or when `checkStep` finds the formula itself.
 */
export function answerOf(
  list: CountedList,
  row: number,
  at: PlacedText,
  { closing }: AgainForms
): 'left' | number | undefined {
  const col = columnTaken(list, at, row);
  if (at.text === closing) {
    const column = groupColumns(list, row).map((c) => [c, totalColumn(list, c)] as const);
    // Its other totals can count the row, and then it is no answer that leaves the row out.
    const counts = column.some(([c, own]) => countRow(list, row, c, own, [at]).texts[0] !== 0);
    return counts && column.length > 0 ? undefined : 'left';
  }
  return col === undefined || totalColumn(list, col).kind === 'group' ? undefined : col;
}

/** How `checkStep` reads the workbook. */
export interface Lookup {
  /** The present formula of a cell. */
  readonly formulaOf: (cell: CellPlace) => PlacedText | undefined;
  /** The part name of a sheet. */
  readonly partOf: (sheet: string) => string | undefined;
}

/**
 * The first total that is wrong for the new row, null when each one is right, or `wait` while the
 * row has no amount.
 */
export function checkStep(
  list: CountedList,
  { row, left, asked, changed, review }: AddedRow,
  { formulaOf, partOf }: Lookup
): CheckStep | 'wait' | null {
  let waits = false;
  for (const cell of asked) {
    const at = formulaOf(cell);
    if (!at || columnTaken(list, at, row) !== cell.takes) continue;
    const column = totalColumn(list, cell.takes);
    const totals = column.kind === 'group' ? undefined : stateOf(list, row, cell.takes, at, column);
    if (totals && holdsAmount(list, row, undefined, cell.takes))
      return { row, cells: [at], totals };
    if (totals) waits = true;
  }
  const isLeft = (at: PlacedText) =>
    left.some((c) => c.row === at.row && c.col === at.col && c.partName === partOf(at.host));
  for (const col of groupColumns(list, row)) {
    const column = totalColumn(list, col);
    // A total with an empty key takes no record of its old day. The row waits for that key.
    const blank = changed && column.blank;
    if ((column.unclear !== undefined && !blank) || column.amounts.size === 0) continue;
    if (!holdsAmount(list, row, new Set(column.amounts.keys()))) {
      waits = true;
      continue;
    }
    const totals = totalsOver(list, col, row).filter((at) => !isLeft(at));
    if (blank) {
      const input = { state: 'input', col, inputs: blank.cols, inputRow: blank.row } as const;
      if (totals.length > 0) return { row, cells: totals, totals: input };
      waits = true;
      continue;
    }
    const check = checkColumn(list, row, col, column, totals);
    if (check) return check;
  }
  // The amount can come later, so this does not wait for it.
  const cells = review.flatMap((cell) => {
    const at = formulaOf(cell);
    return at && readsCells(at.text) && !takesRow(list, at, row) ? [at] : [];
  });
  if (cells.length > 0) return { row, cells };
  return waits ? 'wait' : null;
}

/** The first of `totals` that is wrong for the new row, by the column `col` that they add. */
function checkColumn(
  list: CountedList,
  row: number,
  col: number,
  column: TotalColumn,
  totals: readonly PlacedText[]
): CheckStep | null {
  const { column: all, texts } = countRow(list, row, col, column, totals);
  const { times, rows } = all;
  if (times === undefined) {
    const blank = [...column.keys].filter((c) => !isFilled(list.part, row, c));
    if (blank.length === 0 || totals.length === 0) return null;
    return { row, cells: totals, totals: { state: 'input', col, inputs: blank } };
  }
  const twice = { state: 'twice', col, rows } as const;
  const more = totals.filter((_, k) => (texts[k] ?? 0) > 1);
  if (times > 1 || more.length > 0) {
    const without = rows.flatMap((r): PlacedText[] => {
      const at = r === row ? undefined : textAt(list, r, col);
      const text = at && withoutRow(at.text, at.host, list.name, row);
      return text === undefined ? [] : [{ ...at!, text }];
    });
    return { row, cells: more.length > 0 ? more : totals, totals: twice, without };
  }
  const none = totals.filter((_, k) => texts[k] === 0);
  const [first] = none;
  if (!first) return null;
  if (times === 0) {
    const formula = ownTotal(list, row, col, column);
    const missing = { state: 'missing', col, ...(formula !== undefined && { formula }) } as const;
    return { row, cells: none, totals: missing };
  }
  // The new row has its total, and a sum of single cells does not name it. Another total that counts
  // the row can be in a part that this formula leaves out.
  const opening = rows.includes(row) ? withRow(first.text, first.host, list.name, row) : undefined;
  if (opening === undefined) return null;
  return { row, cells: [first], totals: { state: 'missing', col }, opening };
}

/** The name of a cell of the list. */
export const cellOf = ({ name }: CountedList, row: number, col: number): string =>
  `${name}!${formatCellRef({ row, col })}`;
