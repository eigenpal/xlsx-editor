// The formulas in the records of a sheet filter, and the amounts that they take (`record-watch.ts`).
//
// A list can hold an amount outside its columns: the net amount `F2=C2-D2`, with an empty column E
// next to the filter A1:D5. Such a cell takes an amount of its own record through single cells, so a
// balance or a total of it is a balance or a total of the records. The checks of every sheet read
// this from one set of formulas, which the pass over the edited sheet fills.
//
// The formulas are the `x:f` of the cells that exist (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40).
// Nothing loops over the rows or columns that a reference names.

import { cellKey } from '../workbook/sheet-index.ts';

/** The records of the sheet filter that a row edit meets, as 0-based rows and columns. */
export interface RecordScope {
  readonly left: number;
  readonly right: number;
  /** The first record, directly below the header row. */
  readonly top: number;
  readonly bottom: number;
  /**
   * For a delete: the columns outside the list whose cell in the deleted row takes an amount of the
   * record (`RecordCells.amountColumns`, `ownRowRead`), in order.
   */
  readonly amounts?: readonly number[];
  /**
   * For a delete: the cell of the deleted row whose amounts of other records a range would lose with
   * no error value (`record-lost.ts`), or undefined.
   */
  readonly lostBy?: (r: RecordRead) => string | undefined;
}

/**
 * The records with the columns of the list: the filter columns, and the columns with data in the
 * records that touch them, such as an amount that was added beside the filter.
 */
export interface ListScope extends RecordScope {
  readonly filterLeft: number;
  readonly filterRight: number;
  /** The nearest rows with data in the list: above the new row, from the new row, and after it. */
  readonly before?: number;
  readonly after?: number;
  readonly second?: number;
  /** The nearest rows with data in each column of the list, on each side of the new row. */
  readonly edges: ReadonlyMap<number, { above?: number; below?: number }>;
  /** The same rows for each column of the sheet, also outside the list. */
  readonly data: ReadonlyMap<number, { above?: number; below?: number }>;
  /** How many records have data in the list. */
  readonly records: number;
  /** Whether a cell of the edited sheet holds a value or a formula. */
  readonly filled?: (row: number, col: number) => boolean;
}

/** The rows and columns of one reference into the edited sheet. */
export interface RecordRead {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
  /** Both ends name their row with no `$`. */
  readonly relative?: boolean;
  /** Both ends name their row with a `$`. */
  readonly fixed?: boolean;
  /** The end of a range whose row has no `$`, when the other end has one: `C5` in `C$1:C5`. */
  readonly moving?: 'top' | 'bottom';
  /** A range of one column, or with one `$` row. One row of it (`C$2:C2`) is still a list. */
  readonly list?: boolean;
  /** An operator that compares its operands is next to it: `-`, `/`, or a comparison. */
  readonly compared?: boolean;
  /** An operator that scales is next to it: `*` or `/`. */
  readonly scaled?: boolean;
  /** The side of a range that `:` builds from another operand, whose other end is not known. */
  readonly open?: 'start' | 'end';
}

export interface Host {
  readonly row: number;
  readonly col: number;
}

/** A formula of the edited sheet outside the records, with each reference into that sheet. */
export interface OutsideCell extends Host {
  readonly all: readonly RecordRead[];
}

/** What the checks read of a formula besides its references into the edited sheet. */
export interface RecordText {
  /** The single cells of its own sheet that it reads, when that is not the edited sheet. */
  readonly local: () => readonly Host[];
  /** Whether it divides, as a share of a total does. */
  readonly divides: () => boolean;
  /** Whether it subtracts, as a total less the newer records does. */
  readonly subtracts: () => boolean;
  /** Whether it reads a defined name or another sheet, which can hold a total. */
  readonly links: () => boolean;
}

export const oneRow = (r: RecordRead) => r.top === r.bottom && !r.open;
/** One cell, or the cells of one record: not a range that can hold more records. */
export const single = (r: RecordRead) => oneRow(r) && !r.list;
export const holds = (r: RecordRead, col: number) => r.left <= col && r.right >= col;

/** The index of the first number of a sorted list that is `value` or more. */
function firstFrom(sorted: readonly number[], value: number): number {
  let low = 0;
  let high = sorted.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (sorted[middle]! < value) low = middle + 1;
    else high = middle;
  }
  return low;
}

/** Whether a sorted list of columns has one in the columns of a read. */
export const meets = (cols: readonly number[], { left, right }: RecordRead): boolean =>
  (cols[firstFrom(cols, left)] ?? Infinity) <= right;

/** Whether no range of `spans` holds the columns of a read. The answer takes one binary search. */
export function outsideOf(spans: readonly RecordRead[]): (r: RecordRead) => boolean {
  const sorted = [...spans].sort((a, b) => a.left - b.left);
  const lefts = sorted.map((s) => s.left);
  // The widest right column of the ranges up to each one.
  let widest = -1;
  const rights = sorted.map((s) => (widest = Math.max(widest, s.right)));
  return (r) => {
    const count = firstFrom(lefts, r.left + 1);
    return count === 0 || rights[count - 1]! < r.right;
  };
}

/** What the formula of a record reads. `SUM(C3:C3)` in row 3 reads its own record. */
export const recordReads = (given: readonly RecordRead[], row: number): readonly RecordRead[] =>
  given.map((r) =>
    r.list && r.relative && r.top === row && oneRow(r) ? { ...r, list: false } : r
  );

/** One key for the columns of a range and the end of it that is in the row of its cell. */
const endKey = (side: 'top' | 'bottom', { left, right }: RecordRead) => `${side}:${left}:${right}`;

/** The ranges that a cell in the row `row` reads with an end in that row, for `ownRowRead`. */
export const rangeEnds = (reads: readonly RecordRead[], row: number): readonly string[] =>
  reads.flatMap((r) =>
    single(r)
      ? []
      : (['top', 'bottom'] as const).filter((s) => r[s] === row).map((s) => endKey(s, r))
  );

/**
 * For a cumulative range in the row `row` of a record, the cells of that record in it: `C5` of
 * `SUM(C$1:C5)` in row 5, or with the newest record first, `C2` of `SUM(C2:C$5)` in row 2.
 * `nearEnds` gives the `rangeEnds` of the cells directly above and below, each in its own row.
 *
 * A range is cumulative when its only end with a relative row (18.17.2.3.1) is in the row of its
 * cell. Another range that ends or starts there can be a total beside the list. It is cumulative
 * only when the next cell above or below has the same form in its own row.
 */
export function ownRowRead(
  r: RecordRead,
  row: number,
  nearEnds: () => ReadonlySet<string>
): RecordRead | undefined {
  if (single(r) || r.open) return undefined;
  const same = (side: 'top' | 'bottom') => r[side] === row && nearEnds().has(endKey(side, r));
  if (!(r.moving && r[r.moving] === row) && !same('bottom') && !same('top')) return undefined;
  return { top: row, bottom: row, left: r.left, right: r.right };
}

/**
 * The forms of a read that a filled column repeats in each record, as keys. A cell has its distance
 * to the record, so `E2` in H2 and `E3` in H3 have one form. A range that ends or starts in the row
 * of its cell has its other end: `SUM(C$1:C3)` in row 3 and `SUM(C$1:C4)` in row 4 have one form.
 */
export function formsOf(r: RecordRead, { row, col }: Host): readonly string[] {
  if (r.open) return [];
  if (single(r)) return [`${col}:${r.left}:${r.right}:${r.top - row}`];
  return (['top', 'bottom'] as const)
    .filter((end) => r[end] === row)
    .map((end) => formOfEnd(end, r, col));
}

/** The form of a range in the column `col` whose end `end` is in the row of its cell. */
export const formOfEnd = (end: 'top' | 'bottom', r: RecordRead, col: number) =>
  `${col}:${r.left}:${r.right}:${end}:${end === 'top' ? r.bottom : r.top}`;

/** The rows and columns of the records, as tests of one read. */
export class RecordArea {
  readonly scope: ListScope;
  constructor(scope: ListScope) {
    this.scope = scope;
  }
  inRows = (r: RecordRead) => r.top <= this.scope.bottom && r.bottom >= this.scope.top;
  inList = (r: RecordRead) =>
    this.inRows(r) && r.left <= this.scope.right && r.right >= this.scope.left;
  /** Whether a read meets the columns of the filter, in any row. */
  inFilter = (r: RecordRead) =>
    r.left <= this.scope.filterRight && r.right >= this.scope.filterLeft;
}

/** A formula in the rows of the records, with what it reads. */
export interface RecordCell extends Host {
  /** The reads of one row, in the rows of the records. */
  readonly reads: readonly RecordRead[];
  /** The other reads that meet the records. */
  readonly ranges: readonly RecordRead[];
  /** The reads that are a fixed value (`RecordCells.fixedValues`). */
  readonly fixed: ReadonlySet<RecordRead>;
  /** It reads an amount of its own record: a single cell of the list in another column. */
  readonly own: boolean;
  /** For the first data of a column on a side of the new row: its other reads (`isRest`). */
  readonly head?: RecordHead;
}

/** What a formula next to the new row reads besides the records. */
interface RecordHead {
  /** The single cells above and below the records. */
  readonly outside: readonly RecordRead[];
  readonly divides: boolean;
  readonly subtracts: boolean;
  readonly links: boolean;
}

/** Whether a formula has a range of amounts, one that takes the new record, or a whole list. */
export interface RecordRanges {
  readonly ranged: boolean;
  readonly takes: boolean;
  readonly whole: boolean;
}

/**
 * What a total of the list does with the new row: it takes it, or it stops next to it at an end of
 * the list.
 */
export type TotalRole = 'takes' | 'stops';

/** What a set of formulas reads, with the formulas that they read. */
interface Reach extends Pick<RecordRanges, 'takes' | 'whole'> {
  readonly cells: ReadonlySet<RecordCell>;
  readonly own: boolean;
}

/** The columns of a row, in order, with their formulas. */
interface SortedRow {
  readonly cols: readonly number[];
  readonly cells: readonly RecordCell[];
}

/** The amounts of the records in the cells that hold formulas. */
interface Amounts {
  /** The columns of `amountColumns` in all rows, in order, and their first and last such rows. */
  readonly cols: readonly number[];
  readonly spans: ReadonlyMap<number, { readonly top: number; readonly bottom: number }>;
}

/**
 * The most steps that the checks of one edit take from formula to formula. A step is a formula that
 * a reference names, so the cells that a formula reads and that hold no formula cost nothing.
 */
const MAX_CELL_STEPS = 1_000_000;

/** The formulas of the records of one edit. Add each one first, then read them. */
export class RecordCells {
  readonly area: RecordArea;
  /** The edited row: the row of the new record. */
  private readonly at: number;
  private readonly rows = new Map<number, Map<number, RecordCell>>();
  private readonly sorted = new Map<number, SortedRow>();
  private readonly next = new Map<number, readonly [number | undefined, number | undefined]>();
  /** The rows with formulas, in order (`rowOrder`). */
  private order: readonly number[] | undefined;
  private amounts: Amounts | undefined;
  /** The columns of a row whose cell takes an amount of its record (`amountColumns`). */
  private readonly amountRows = new Map<number, readonly number[]>();
  private readonly ranges = new Map<RecordCell, RecordRanges>();
  /** The columns with no data above the new row, by the row of their first data, in order. */
  private heads: ReadonlyMap<number, readonly number[]> | undefined;
  /** How many records hold each form (`formsOf`). */
  private forms: ReadonlyMap<string, number> | undefined;
  private readonly latest = new Map<RecordCell, ReadonlySet<RecordCell> | undefined>();
  /** The cells of the edited sheet outside the records that hold a total. */
  private readonly totals = new Map<number, TotalRole>();
  /** The other cells there with a formula, such as a sum of totals. */
  private readonly computed = new Set<number>();
  /** Each formula of the edited sheet outside the records, by its cell. */
  readonly outside = new Map<number, OutsideCell>();
  /** Whether a balance stays without the new record (`leavesOut`). */
  private readonly left = new Map<RecordCell, boolean>();
  private steps = 0;

  constructor(at: number, scope: ListScope) {
    this.at = at;
    this.area = new RecordArea(scope);
  }

  /** Whether the formulas have more links than the checks follow. No answer is certain then. */
  get full(): boolean {
    return this.steps > MAX_CELL_STEPS;
  }

  /** Count steps of a check that reads the same formulas more than once. */
  spend(steps: number): void {
    this.steps += steps;
  }

  /** Each formula of the records. */
  *all(): Iterable<RecordCell> {
    for (const cells of this.rows.values()) yield* cells.values();
  }

  /** Add the formula of a record, with what it reads (`recordReads`). */
  add(
    { row, col }: Host,
    all: readonly RecordRead[],
    fixed: ReadonlySet<RecordRead>,
    text?: RecordText
  ): void {
    const { inRows, inList, scope } = this.area;
    const edge = scope.data.get(col);
    const beside = text && (edge?.below === row || edge?.above === row);
    let cells = this.rows.get(row);
    if (!cells) this.rows.set(row, (cells = new Map()));
    const met = all.filter(inRows);
    cells.set(col, {
      row,
      col,
      reads: met.filter(oneRow),
      ranges: met.filter((r) => !oneRow(r)),
      fixed,
      own: met.some(
        (r) => single(r) && r.top === row && inList(r) && !fixed.has(r) && !holds(r, col)
      ),
      ...(beside && {
        head: {
          outside: all.filter((r) => single(r) && !inRows(r)),
          divides: text.divides(),
          subtracts: text.subtracts(),
          links: text.links(),
        },
      }),
    });
  }

  /** Add a formula of the edited sheet outside the records, with what it reads. */
  addOutside({ row, col }: Host, all: readonly RecordRead[]): void {
    this.outside.set(cellKey(row, col), { row, col, all });
    const role = this.roleOf(all.filter((r) => !oneRow(r)));
    if (role) this.totals.set(cellKey(row, col), role);
    else this.computed.add(cellKey(row, col));
  }

  /** What the ranges of a total do with the new row. One that takes it decides. */
  roleOf(ranges: readonly RecordRead[]): TotalRole | undefined {
    const { at } = this;
    const { top, bottom } = this.area.scope;
    if (ranges.some((r) => r.top < at && r.bottom >= at)) return 'takes';
    const stops = ranges.some((r) =>
      at === top ? r.top === at && r.bottom >= bottom : r.top <= top && r.bottom === at - 1
    );
    return stops && (at === top || at === bottom + 1) ? 'stops' : undefined;
  }

  /** The total in the cell that a read of one cell names, or undefined. */
  totalAt(r: RecordRead): TotalRole | undefined {
    if (r.left !== r.right) return undefined;
    const known = this.totals.get(cellKey(r.top, r.left));
    const [cell] = known ? [] : this.formulasAt(r.top, r);
    return known ?? (cell && this.roleOf(cell.ranges));
  }

  cellAt({ row, col }: Host): RecordCell | undefined {
    return this.rows.get(row)?.get(col);
  }

  /** The formulas of one row in the columns of a read. */
  formulasAt(row: number, read: RecordRead): readonly RecordCell[] {
    const cells = this.rows.get(row);
    if (!cells || this.full) return [];
    if (read.left === read.right) return [cells.get(read.left)].filter((c) => c !== undefined);
    let known = this.sorted.get(row);
    if (!known) {
      const list = [...cells.values()].sort((a, b) => a.col - b.col);
      this.sorted.set(row, (known = { cols: list.map((c) => c.col), cells: list }));
    }
    const found = known.cells.slice(
      firstFrom(known.cols, read.left),
      firstFrom(known.cols, read.right + 1)
    );
    this.steps += found.length;
    return found;
  }

  /** The formulas in the cells of a range. Each row of the range that holds a formula is a step. */
  formulasIn(range: RecordRead): readonly RecordCell[] {
    const rows = this.rowOrder();
    const found: RecordCell[] = [];
    for (let k = firstFrom(rows, range.top); k < rows.length && rows[k]! <= range.bottom; k += 1) {
      this.steps += 1;
      if (this.full) return [];
      for (const c of this.formulasAt(rows[k]!, range)) found.push(c);
    }
    return found;
  }

  /**
   * The reads of one cell with a `$` row that give a formula a fixed value, such as a rate, and not
   * a part of a sum. In the filter, only another record uses a cell so. A sum has another read of
   * the same column, so these are no fixed values:
   *
   * - A cell with a range or a relative read of its column: `$C$2+SUM(C3:C5)`.
   * - A cell added to the amount of the record itself: `C3+$C$2`. A share `C3/C$2` is one.
   * - Two `$` cells of one column: `$E$2+$E$3`. Beside the filter, a rate and a fee are two fixed
   *   values when an operator scales one of them (`C3*$E$2+$E$3`), or when a record uses them with
   *   its own amount (`C3-$E$2-$E$3`) and they are fewer than the records.
   * - An amount of the record whose balance the formula continues: `H2-$C$2` in H3.
   * - For a formula outside the records, a cell that takes an amount of its record: `$F$3` with
   *   `F3=C3-D3`.
   */
  fixedValues(all: readonly RecordRead[], record: Host | undefined): ReadonlySet<RecordRead> {
    const { inRows, inList, inFilter, scope } = this.area;
    const cells: RecordRead[] = [];
    const own: RecordRead[] = [];
    const others: RecordRead[] = [];
    // The rows of the other records that the formula reads with no `$`, or in its own column.
    const carried = new Set<number>();
    for (const r of all) {
      if (!inRows(r)) continue;
      if (record && single(r) && r.top !== record.row && (!r.fixed || holds(r, record.col)))
        carried.add(r.top);
      const value = () => (record ? !holds(r, record.col) : inFilter(r) || !this.takesAmount(r));
      if (r.fixed && single(r) && value()) cells.push(r);
      else if (single(r) && r.top === record?.row) own.push(r);
      else others.push(r);
    }
    const groups = new Map<string, { rows: Set<number>; scaled: boolean }>();
    const columns = (r: RecordRead) => `${r.left}:${r.right}`;
    for (const r of cells) {
      let known = groups.get(columns(r));
      if (!known) groups.set(columns(r), (known = { rows: new Set(), scaled: false }));
      known.rows.add(r.top);
      known.scaled ||= r.scaled === true;
    }
    const records = scope.bottom - scope.top + 1;
    const amount = own.some(inList);
    const free = outsideOf(others);
    const alone = outsideOf(own);
    return new Set(
      cells.filter((r) => {
        const { rows, scaled } = groups.get(columns(r))!;
        if (!free(r) || !(alone(r) || r.scaled || r.compared)) return false;
        if (!inFilter(r)) return rows.size === 1 || scaled || (amount && rows.size < records);
        if (!record || r.top === record.row || rows.size > 1) return false;
        return r.scaled === true || !carried.has(r.top);
      })
    );
  }

  /**
   * The reads of one row without the fixed values. These `$` cells are parts of a sum, also when an
   * operator scales them, and that is known only when each formula of the records is:
   *
   * - Two or more cells of one column, one of which takes an amount of its record:
   *   `$F$2*2+$F$3*2`.
   * - A cell added to an amount of the same column with no `$`, in a formula that the records do not
   *   repeat: `F$2*2+F3*2`. In a comparison (`F3/F$2`) it stays a fixed value.
   */
  countedReads(
    { reads, fixed }: Pick<RecordCell, 'reads' | 'fixed'>,
    host: Host | undefined
  ): readonly RecordRead[] {
    if (fixed.size === 0) return reads;
    const rest = reads.filter((r) => !fixed.has(r));
    const columns = (r: RecordRead) => `${r.left}:${r.right}`;
    const first = new Map<string, number>();
    const sums = new Set<string>();
    const amount = (r: RecordRead) => this.area.inList(r) || this.takesAmount(r);
    if (fixed.size > 1) {
      const several = new Set<string>();
      for (const r of fixed) {
        const row = first.get(columns(r));
        if (row === undefined) first.set(columns(r), r.top);
        else if (row !== r.top) several.add(columns(r));
      }
      for (const r of several.size > 0 ? fixed : [])
        if (several.has(columns(r)) && !sums.has(columns(r)) && this.takesAmount(r))
          sums.add(columns(r));
    }
    for (const r of rest.length > 0 ? fixed : []) {
      if (!host || r.compared || sums.has(columns(r))) continue;
      const same = rest.filter((q) => columns(q) === columns(r));
      if (same.length > 0 && amount(r) && !same.some((q) => this.repeatsRead(q, host)))
        sums.add(columns(r));
    }
    return sums.size === 0 ? rest : reads.filter((r) => !fixed.has(r) || sums.has(columns(r)));
  }

  /** The cells of a row that take an amount of their record through single cells of that record. */
  private amountsOf(cells: ReadonlyMap<number, RecordCell>): readonly number[] {
    let found = [...cells.values()].filter((c) => c.own);
    const cols: number[] = [];
    let rest = found.length === 0 ? [] : [...cells.values()].filter((c) => !c.own);
    while (found.length > 0 && !this.full) {
      for (const c of found) cols.push(c.col);
      cols.sort((a, b) => a - b);
      const more = rest.filter((c) => c.reads.some((r) => r.top === c.row && meets(cols, r)));
      // The first pass reads each formula once. For a later pass, each read left is a step.
      if (more.length > 0) for (const c of rest) this.steps += c.reads.length;
      const taken = new Set(more);
      rest = rest.filter((c) => !taken.has(c));
      found = more;
    }
    return cols;
  }

  private known(): Amounts {
    if (this.amounts) return this.amounts;
    const spans = new Map<number, { top: number; bottom: number }>();
    for (const row of this.rows.keys()) {
      for (const col of this.amountColumns(row)) {
        const span = spans.get(col);
        if (!span) spans.set(col, { top: row, bottom: row });
        else {
          span.top = Math.min(span.top, row);
          span.bottom = Math.max(span.bottom, row);
        }
      }
    }
    const cols = [...spans.keys()].sort((a, b) => a - b);
    return (this.amounts = { cols, spans });
  }

  /** The columns whose cell in a row takes an amount of its record, in order. */
  amountColumns(row: number): readonly number[] {
    let cols = this.amountRows.get(row);
    if (!cols) {
      const cells = this.rows.get(row);
      this.amountRows.set(row, (cols = cells ? this.amountsOf(cells) : []));
    }
    return cols;
  }

  /** Whether a column holds such amounts in some record. A row below the list can continue it. */
  isAmountColumn = (r: RecordRead): boolean => meets(this.known().cols, r);

  /** Whether a read names a formula that takes an amount of its record, or a range has such ones. */
  takesAmount(r: RecordRead): boolean {
    if (oneRow(r)) return meets(this.amountColumns(r.top), r);
    if (r.left !== r.right) return this.isAmountColumn(r);
    const span = this.known().spans.get(r.left);
    return span !== undefined && r.top <= span.bottom && r.bottom >= span.top;
  }

  /**
   * Whether a formula takes an amount of a record in the rows `rows`: from the list, or through the
   * cells of that record in other columns, such as the net amount `F2=C2-D2` in `G3=G2+F2`.
   */
  readsAmount(cell: RecordCell, rows: readonly number[]): boolean {
    const { inList, inFilter } = this.area;
    return cell.reads.some(
      (r) =>
        rows.includes(r.top) &&
        !holds(r, cell.col) &&
        ((single(r) && inList(r) && !cell.fixed.has(r)) ||
          (!(cell.fixed.has(r) && inFilter(r)) && this.takesAmount(r)))
    );
  }

  /** How many records hold a form. The pass reads each formula of the records once. */
  countOf(form: string): number {
    if (!this.forms) {
      const counts = new Map<string, number>();
      for (const cells of this.rows.values())
        for (const c of cells.values())
          for (const f of new Set([...c.reads, ...c.ranges].flatMap((r) => formsOf(r, c))))
            counts.set(f, (counts.get(f) ?? 0) + 1);
      this.forms = counts;
    }
    return this.forms.get(form) ?? 0;
  }

  /** Whether two or more records, and more than half of the records with data, hold a form. */
  isFilled(form: string): boolean {
    const count = this.countOf(form);
    return count > 1 && count * 2 > this.area.scope.records;
  }

  /** Whether most records repeat a read of the record `cell` for their own row. */
  repeatsRead = (r: RecordRead, cell: Host): boolean =>
    formsOf(r, cell).some((form) => this.isFilled(form));

  /** Whether a read is one cell of a filled balance (`isFilled`), also through its own record. */
  isBalance(r: RecordRead): boolean {
    if (!single(r) || !this.area.inRows(r)) return false;
    const { cells } = this.reach(this.formulasAt(r.top, r), true);
    return [...cells].some((c) =>
      this.amountRanges(c).some((q) => formsOf(q, c).some((form) => this.isFilled(form)))
    );
  }

  /**
   * Whether a balance (`SUM(C$1:C3)` in D3) goes on after rows whose balance is still empty: the
   * next cell with data in its column, on the side `side` of the new row, holds the same form.
   * `form` must be the form of a filled column, so the two totals of two groups do not count.
   */
  goesOn({ col }: Host, form: string, side: 'above' | 'below'): boolean {
    const row = this.area.scope.data.get(col)?.[side];
    const next = row === undefined ? undefined : this.cellAt({ row, col });
    if (!next || !this.isFilled(form)) return false;
    return [...next.reads, ...next.ranges].some((r) => formsOf(r, next).includes(form));
  }

  /**
   * Whether a read of one row meets the first data of a column, with no record above the new row.
   * With the newest record first, the latest balance is there.
   */
  readsFirst(r: RecordRead): boolean {
    const { before, data } = this.area.scope;
    if (before !== undefined || !oneRow(r)) return false;
    if (!this.heads) {
      const heads = new Map<number, number[]>();
      for (const [col, { above, below }] of data) {
        if (above !== undefined || below === undefined) continue;
        const cols = heads.get(below);
        if (cols) cols.push(col);
        else heads.set(below, [col]);
      }
      for (const cols of heads.values()) cols.sort((a, b) => a - b);
      this.heads = heads;
    }
    return meets(this.heads.get(r.top) ?? [], r);
  }

  /**
   * The balances that a read of the first data (`readsFirst`) meets, when the newest record is
   * first. Each one is given as the cells of its record that make the balance.
   */
  latestBalances(r: RecordRead): readonly ReadonlySet<RecordCell>[] {
    const { data } = this.area.scope;
    return this.formulasAt(r.top, r).flatMap((c) => {
      const { above, below } = data.get(c.col) ?? {};
      if (above !== undefined || below !== c.row) return [];
      if (!this.latest.has(c)) this.latest.set(c, this.latestOf(c));
      return this.latest.get(c) ?? [];
    });
  }

  /**
   * The cells that make the balance of the first record, or undefined when `cell` holds none:
   *
   * - A cumulative range from its own row to a later one, `SUM(C2:C$5)`, that a second record
   *   repeats. One such range alone is a total. The range can start in the next row, as the balance
   *   before the record does: `SUM(C3:C$6)` in D2, with `SUM(C4:C$6)` in D3. A total less that
   *   range is the balance of the oldest record.
   * - A total less the newer records, `SUM(C$1:C$5)-SUM(C$1:C2)+C2` (`isRest`).
   * - A cell of a later record that continues the balance, `E3+C2`, also through other columns of
   *   the record, such as `G2+C2` with `G2=H3`. It takes an amount of the record or of the later one.
   *   A range of its own column below it counts too: `C2+INDEX(D3:D$6,1)` in D2.
   *
   * A cell that computes with such a balance (`ROUND(E2,2)`) counts too.
   */
  private latestOf(cell: RecordCell): ReadonlySet<RecordCell> | undefined {
    const { inList } = this.area;
    const made = this.reach([cell], true).cells;
    if (this.isRest([...made])) return made;
    for (const c of made) {
      const next = this.cellAt({ row: c.row + 1, col: c.col });
      const follows = (r: RecordRead) =>
        next?.ranges.some(
          (n) =>
            n.top === r.top + 1 && n.bottom === r.bottom && n.left === r.left && n.right === r.right
        );
      const grows = c.ranges.some(
        (r) =>
          (inList(r) || this.takesAmount(r)) &&
          (r.top === c.row
            ? formsOf(r, c).some((form) => this.countOf(form) > 1)
            : r.top === c.row + 1 && follows(r) && !this.hasTotal([c]))
      );
      if (grows) return new Set([c]);
      const later = c.ranges.filter((r) => holds(r, c.col));
      for (const r of [...c.reads, ...later]) {
        if (r.top <= c.row) continue;
        const own = this.reach(this.formulasAt(c.row, r), true).cells;
        for (const o of own) this.steps += o.reads.length;
        const turns = (o: RecordCell) => o.reads.some((q) => q.top === r.top && holds(q, c.col));
        if (this.full || !(own.has(c) || [...own].some(turns))) continue;
        const loop = new Set([c, ...own]);
        if ([...loop].some((o) => this.readsAmount(o, [o.row, o.row + 1, r.top]))) return loop;
      }
    }
    return undefined;
  }

  /** Whether a read can name the balance next to the new row, before each formula is known. */
  nextToNew(r: RecordRead): boolean {
    const { at } = this;
    const { top, bottom, before, after, data } = this.area.scope;
    if (at <= top || at > bottom || !oneRow(r) || !this.area.inRows(r)) return false;
    if (r.left !== r.right) return r.top === before || r.top === after;
    const edge = data.get(r.left);
    return r.top === edge?.above || r.top === edge?.below;
  }

  /**
   * Whether a read (`nextToNew`) names a balance that stays without the new record, although the
   * new row is directly next to its range:
   *
   * - `D3=SUM(C$1:C3)` above the new row 4, or with the newest record first, `D4=SUM(C4:C$5)`
   *   below it. The range can be in another column of the record: `H3=ROUND(D3,2)`.
   * - Below the new row, a total less the newer records (`isRest`). Above it, this balance takes the
   *   new record.
   *
   * With an amount between the range and the new row, the balance is of another group.
   */
  leavesOut(r: RecordRead): boolean {
    return this.formulasAt(r.top, r).some((cell) => {
      let known = this.left.get(cell);
      if (known === undefined) this.left.set(cell, (known = this.staysWithout(cell)));
      return known;
    });
  }

  private staysWithout(cell: RecordCell): boolean {
    const { at } = this;
    const { before, after, data } = this.area.scope;
    const above = cell.row < at;
    const made = [...this.reach([cell], true).cells];
    if (this.isRest(made)) return !above;
    return made.some((c) =>
      this.amountRanges(c).some((r) => {
        if (r.open) return false;
        const edge = r.left === r.right ? data.get(r.left) : { above: before, below: after };
        return above
          ? r.bottom < at && r.bottom >= (edge?.above ?? at - 1)
          : r.top >= at && r.top <= (edge?.below ?? at);
      })
    );
  }

  /**
   * Whether formulas of the first record subtract the newer records from a total of the list. The
   * range from the header row ends in its own row, so in the first record it leaves out no newer
   * one, and the result is the latest balance. The parts can be in more than one cell of the record.
   *
   * A share (`SUM(C$1:C2)/SUM(C$1:C$5)`) has the same ranges, but it divides. A typed amount less
   * such a range is a budget, whose first record is the oldest one.
   */
  private isRest(made: readonly RecordCell[]): boolean {
    const newer = made.some((c) =>
      this.amountRanges(c).some(
        (r) =>
          r.bottom === c.row &&
          r.top < c.row &&
          (r.moving === 'bottom' || formsOf(r, c).some((form) => this.countOf(form) > 1))
      )
    );
    if (!newer || !made.some((c) => c.head?.subtracts)) return false;
    const own = () => made.some((c) => this.readsAmount(c, [c.row]));
    if (made.some((c) => c.head?.divides) && !own()) return false;
    return this.hasTotal(made);
  }

  /**
   * Whether formulas of the first record read a total that takes the new one: a range over later
   * records too, or a cell that holds one. A total can also come from a defined name, another sheet,
   * or a cell that computes with totals. The store does not follow these, so each one counts.
   */
  private hasTotal(made: readonly RecordCell[]): boolean {
    return made.some((c) => {
      if (c.head?.links) return true;
      if (this.amountRanges(c).some((r) => r.top < this.at && r.bottom > c.row)) return true;
      // A cell in the row of the record is a part of the balance, unless its row has a `$`.
      const cells = c.reads.filter((r) => single(r) && (r.top !== c.row || r.fixed));
      return [...(c.head?.outside ?? []), ...cells].some(
        (r) =>
          this.totalAt(r) === 'takes' ||
          this.computed.has(cellKey(r.top, r.left)) ||
          this.formulasAt(r.top, r).length > 0
      );
    });
  }

  /** The ranges of a formula that hold amounts of the list, or amounts that other columns take. */
  private amountRanges(cell: RecordCell): readonly RecordRead[] {
    return cell.ranges.filter((r) => this.area.inList(r) || this.takesAmount(r));
  }

  /** What the ranges of a formula with amounts (`amountRanges`) do with the new record. */
  rangesOf(cell: RecordCell): RecordRanges {
    let known = this.ranges.get(cell);
    if (!known) this.ranges.set(cell, (known = this.readRanges(cell)));
    return known;
  }

  private readRanges(cell: RecordCell): RecordRanges {
    const { scope } = this.area;
    const ranges = this.amountRanges(cell);
    const takes = ranges.some((r) => r.top < this.at && r.bottom >= this.at);
    return {
      ranged: ranges.length > 0,
      takes,
      whole: takes && ranges.some((r) => r.top <= scope.top && r.bottom >= scope.bottom),
    };
  }

  /**
   * Whether no formula of the read column is between the read cell and the row `row`, such as in
   * `E4=D2` with an empty `D3`. The loops read the rows that hold formulas, once for each cell.
   */
  isNext(cell: Host, row: number): boolean {
    const [above, below] = this.nextRows(cell);
    return row > cell.row ? (below ?? row) >= row : (above ?? row) <= row;
  }

  private rowOrder(): readonly number[] {
    return (this.order ??= [...this.rows.keys()].sort((a, b) => a - b));
  }

  /** The nearest rows above and below a cell that hold a formula in its column. */
  nextRows(cell: Host): readonly [number | undefined, number | undefined] {
    const rows = this.rowOrder();
    const key = cellKey(cell.row, cell.col);
    let known = this.next.get(key);
    if (!known) {
      const from = (step: 1 | -1) => {
        let k = step > 0 ? firstFrom(rows, cell.row + 1) : firstFrom(rows, cell.row) - 1;
        while (k >= 0 && k < rows.length && !this.rows.get(rows[k]!)!.has(cell.col)) {
          this.steps += 1;
          if (this.full) return undefined;
          k += step;
        }
        return rows[k];
      };
      this.next.set(key, (known = [from(-1), from(1)]));
    }
    return known;
  }

  /** What formulas read through single cells: only of their own record, or of each record. */
  reach(start: readonly RecordCell[], ownRow: boolean): Reach {
    const cells = new Set<RecordCell>();
    const queue = [...start];
    for (let c = queue.pop(); c && !this.full; c = queue.pop()) {
      this.steps += 1;
      if (cells.has(c)) continue;
      cells.add(c);
      for (const r of c.reads)
        if (!ownRow || r.top === c.row)
          for (const next of this.formulasAt(r.top, r)) queue.push(next);
    }
    const all = [...cells];
    return {
      cells,
      own: all.some((c) => c.own),
      takes: all.some((c) => this.rangesOf(c).takes),
      whole: all.some((c) => this.rangesOf(c).whole),
    };
  }

  /**
   * The first formula of the records that reaches, through single cells, an amount directly above
   * the new row and one directly below it. Whatever the columns between them do, it skips the new
   * record. The pass visits each formula once, and each part of a row that formulas read once. A
   * reference to itself through others has no result, so the part of it that is not known yet counts
   * as no amount.
   *
   * A formula that reaches only cells of its own record is on one side. So the pass starts in the
   * rows with a formula that reads another record, and it reads no other row that is not next to
   * the new one. Row totals in a long list cost no steps.
   */
  bothSides(): RecordCell | undefined {
    const ABOVE = 1;
    const BELOW = 2;
    /** The columns with data next to the new row, by that row. */
    const marks = new Map<number, number[]>();
    for (const [col, { above, below }] of this.area.scope.edges)
      for (const row of [above, below])
        if (row !== undefined) {
          const cols = marks.get(row);
          if (cols) cols.push(col);
          else marks.set(row, [col]);
        }
    for (const cols of marks.values()) cols.sort((a, b) => a - b);
    const crossing = new Set<number>();
    for (const [row, cells] of this.rows)
      for (const c of cells.values())
        if (
          c.reads.some((r) => r.top !== row) &&
          this.countedReads(c, c).some((r) => r.top !== row)
        )
          crossing.add(row);

    /** The cells of one row that formulas read, with the side of their amounts. */
    interface Part {
      readonly side: number;
      readonly next: readonly RecordCell[];
    }
    const parts = new Map<string, Part>();
    const partOf = (r: RecordRead): Part => {
      const key = `${r.top}:${r.left}:${r.right}`;
      let part = parts.get(key);
      if (part) return part;
      const next = this.formulasAt(r.top, r).filter(
        (c) => c.reads.length > 0 || this.rangesOf(c).ranged
      );
      const cols = marks.get(r.top) ?? [];
      const amounts = cols.slice(firstFrom(cols, r.left), firstFrom(cols, r.right + 1));
      this.steps += amounts.length;
      const formulas = new Set(next.map((c) => c.col));
      const amount = amounts.some((col) => !formulas.has(col));
      parts.set(key, (part = { side: !amount ? 0 : r.top < this.at ? ABOVE : BELOW, next }));
      return part;
    };
    const sides = new Map<RecordCell | Part, number>();
    const open: { node: RecordCell | Part; next: readonly (RecordCell | Part)[]; k: number }[] = [];
    const enter = (node: RecordCell | Part) => {
      const next =
        'next' in node
          ? node.next
          : this.countedReads(node, node)
              .filter((r) => crossing.has(r.top) || marks.has(r.top))
              .map(partOf);
      sides.set(node, 'next' in node ? node.side : 0);
      open.push({ node, next, k: 0 });
    };
    for (const row of crossing)
      for (const start of this.rows.get(row)!.values()) {
        if (!sides.has(start)) enter(start);
        for (let last = open.at(-1); last; last = open.at(-1)) {
          const next = last.next[last.k];
          if (next && !sides.has(next)) enter(next);
          else if (next) {
            sides.set(last.node, sides.get(last.node)! | sides.get(next)!);
            last.k += 1;
          } else open.pop();
        }
        if (this.full) return undefined;
      }
    for (const row of crossing)
      for (const cell of this.rows.get(row)!.values())
        if (sides.get(cell) === (ABOVE | BELOW)) return cell;
    return undefined;
  }
}
