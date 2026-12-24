// The cells beside the sheet filter that stand for an amount no formula holds yet (`record-watch.ts`).
//
// A list can hold an amount outside its columns: the net amount `F2=C2-D2`, with an empty column E.
// `RecordCells` finds such an amount by its own formula. But a record can still wait for it: `F2` is
// empty, or a user typed a value there, and `F3=C3-D3` is the first formula. A total such as
// `F2+SUM(F3:F5)` names the cell of that record (A1 style, ECMA-376 Part 1, 18.17.2.3.1), so the
// record is a part of the total. A new row above it moves the reference down, and the total leaves
// out the new amount with no error value. The standard gives no rule for this insert.
//
// Nothing in the file marks a column as a list of amounts, and a summary can be in the same rows. So
// a cell counts only on the evidence of the cells themselves:
//
// - The formula that names the cell also takes an amount of the same column (`supported`). For a total
//   in several cells, another part of the total can take it (`RecordTotals`).
// - Two or more records repeat a formula of the column that takes only the amount of its own record,
//   such as `F3=C3-D3` and `F4=C4-D4`. A total, a balance or a comparison with another record is no
//   such formula, so a column of totals beside the list is no column of amounts.
// - With no such repeat, the cell is empty, each formula of the column reads only its own record, and
//   the formula that names the cell names most records. A typed value next to one link, such as `H2=5` and `H4=F4`, can
//   be a fee in a summary, so it does not count.
//
// How full the column is does not count. The work depends on the reads and the formulas that exist.

import {
  formsOf,
  holds,
  oneRow,
  single,
  type Host,
  type RecordCell,
  type RecordCells,
  type RecordRead,
} from './record-cells.ts';

/**
 * What shows that a cell with no amount formula is the place of an amount, besides the formula that
 * names it: the records repeat the amount formula of its column, or only that the cell is empty.
 */
export type AmountPlace = 'repeated' | 'empty';

/**
 * What the formulas of a column in the records show: two records take their amount in the same way,
 * such as `F3=C3-B3` and `F5=C5-B5`, each formula reads only its own record, or neither (`mixed`).
 */
type ColumnForm = 'repeated' | 'own' | 'mixed';

const NONE: ReadonlySet<RecordRead> = new Set();
const known = new WeakMap<RecordCells, AmountPlaces>();

/** The places of the amounts of one edit. Call it when each formula of the records is known. */
export function placesOf(cells: RecordCells): AmountPlaces {
  let places = known.get(cells);
  if (!places) known.set(cells, (places = new AmountPlaces(cells)));
  return places;
}

export class AmountPlaces {
  private readonly cells: RecordCells;
  /** What the formulas of each column with an amount show (`readColumns`). */
  private columns: ReadonlyMap<number, ColumnForm> | undefined;
  private readonly found = new Map<string, AmountPlace | undefined>();

  constructor(cells: RecordCells) {
    this.cells = cells;
  }

  /** Whether a read names one cell with no value and no formula. */
  private isEmpty({ top, bottom, left, right }: RecordRead): boolean {
    const { filled } = this.cells.area.scope;
    return top === bottom && left === right && filled !== undefined && !filled(top, left);
  }

  /**
   * The forms (`formsOf`) of the reads that take the amount of its own record in a formula, or
   * undefined when the formula reads another record or none. A range over a table of rates is no
   * record.
   */
  private ownForms(cell: RecordCell): readonly string[] | undefined {
    const { cells } = this;
    const reads = cell.reads.filter((r) => !cell.fixed.has(r));
    const own = (r: RecordRead) => single(r) && r.top === cell.row && !holds(r, cell.col);
    const amount = (r: RecordRead) => cells.area.inList(r) || cells.takesAmount(r);
    if (cell.ranges.some(amount) || reads.length === 0 || !reads.every(own)) return undefined;
    return reads.filter(amount).flatMap((r) => formsOf(r, cell));
  }

  /**
   * What each column beside the list with an amount shows. One pass reads each formula at most once,
   * as `RecordCells.countOf` does, so it takes no steps. A column that repeats needs no more reads.
   */
  private readColumns(): ReadonlyMap<number, ColumnForm> {
    const { cells } = this;
    const found = new Map<number, ColumnForm>();
    const seen = new Set<string>();
    for (const cell of cells.all()) {
      const { row, col } = cell;
      const known = found.get(col);
      if (known === 'repeated' || cells.full) continue;
      const read = { top: row, bottom: row, left: col, right: col };
      if (cells.area.inList(read) || (!known && !cells.isAmountColumn(read))) continue;
      const forms = this.ownForms(cell);
      if (forms?.some((form) => seen.has(form))) found.set(col, 'repeated');
      else if (!forms) found.set(col, 'mixed');
      else if (!known) found.set(col, 'own');
      // The form of a read starts with the column of its cell.
      for (const form of forms ?? []) seen.add(form);
    }
    return found;
  }

  /**
   * How a read beside the list can name the place of an amount: a cell with no formula, or a copy of
   * one in the same record (`H2=F2`), in a column that holds an amount. A range of one column with no
   * amount in it, such as `F2:F3` above the first one, can be such a place too.
   */
  placeOf(r: RecordRead): AmountPlace | undefined {
    const { cells } = this;
    const { inRows, inList } = cells.area;
    const { top, bottom, left, right } = r;
    if (left !== right || r.open || !inRows(r) || inList(r) || cells.full) return undefined;
    if (!cells.isAmountColumn(r) || cells.takesAmount(r)) return undefined;
    const key = `${top}:${bottom}:${left}`;
    if (this.found.has(key)) return this.found.get(key);
    // A formula that reads itself through others has no result, so it is no place.
    this.found.set(key, undefined);
    const column = (this.columns ??= this.readColumns()).get(left);
    const cell =
      top === bottom && column && column !== 'mixed' ? this.cellPlace(r, column) : undefined;
    const place = top < bottom && column === 'repeated' ? column : cell;
    this.found.set(key, place);
    return place;
  }

  private cellPlace(r: RecordRead, column: 'repeated' | 'own'): AmountPlace | undefined {
    const { cells } = this;
    const [cell] = cells.formulasAt(r.top, r);
    if (!cell) return column === 'repeated' ? column : this.isEmpty(r) ? 'empty' : undefined;
    // A copy reads its own record as the copies in the other records do.
    cells.spend(cell.reads.length);
    const under = cell.reads
      .filter((q) => single(q) && q.top === r.top && q.left !== r.left && !cell.fixed.has(q))
      .filter((q) => formsOf(q, cell).some((form) => cells.countOf(form) > 1))
      .map((q) => this.placeOf(q))
      .filter((p) => p !== undefined);
    if (under.length > 0 && column === 'repeated') return column;
    return under.find((p) => p === 'empty');
  }

  /**
   * The reads of a formula that name a place (`placeOf`), before the evidence of the formula.
   *
   * A typed value with a `$` row can be a rate for the amounts of its own column, as `$F$2` is in
   * `F3*$F$2`, so it is no place. In `$F$2*2+$F$3*2`, each cell has the same form, so it is a part of
   * a sum.
   */
  named(reads: readonly RecordRead[]): readonly RecordRead[] {
    const places = reads.filter((r) => this.placeOf(r) !== undefined);
    if (!places.some((r) => r.fixed && r.scaled)) return places;
    if (reads.length > 8) this.cells.spend(reads.length);
    const free = new Set(reads.filter((r) => !r.fixed && r.left === r.right).map((r) => r.left));
    return places.filter((r) => !(r.fixed && r.scaled && free.has(r.left)) || this.isEmpty(r));
  }

  /**
   * The reads of a formula that name the place of an amount, when the formula also takes an amount of
   * that column. When only an empty cell shows the place, the formula must name the column in more
   * than half of the records with data, as a total does (`RecordTotals`).
   */
  supported(reads: readonly RecordRead[]): ReadonlySet<RecordRead> {
    const { cells } = this;
    const { inRows, scope } = cells.area;
    const places = this.named(reads);
    if (places.length === 0) return NONE;
    // A short formula is read once here, so only a long one takes steps.
    if (reads.length > 8) cells.spend(reads.length);
    const columns = new Map<
      number,
      { amount: boolean; readonly rows: Set<number>; more: number }
    >();
    for (const r of places)
      if (!columns.has(r.left)) columns.set(r.left, { amount: false, rows: new Set(), more: 0 });
    for (const r of reads) {
      if (!inRows(r)) continue;
      // A read of several columns, such as `F3:G3`, is rare.
      if (r.left !== r.right) cells.spend(columns.size);
      const own =
        r.left === r.right ? [r.left] : [...columns.keys()].filter((col) => holds(r, col));
      for (const col of own) {
        const column = columns.get(col);
        if (!column) continue;
        column.amount ||= cells.takesAmount({ ...r, left: col, right: col });
        if (oneRow(r)) column.rows.add(r.top);
        else column.more += Math.min(r.bottom, scope.bottom) - Math.max(r.top, scope.top) + 1;
      }
    }
    return new Set(
      places.filter((r) => {
        const { amount, rows, more } = columns.get(r.left)!;
        const most = () => (rows.size + more) * 2 > scope.records;
        return amount && (this.placeOf(r) === 'repeated' || most());
      })
    );
  }

  /**
   * The reads of one row without the fixed values (`RecordCells.countedReads`). An empty `$` cell is
   * no rate, so it is a part of a sum with an amount of its column: `F$2*2+F3*2`.
   */
  countedReads(
    sum: Pick<RecordCell, 'reads' | 'fixed'>,
    host: Host | undefined
  ): readonly RecordRead[] {
    const { cells } = this;
    const counted = cells.countedReads(sum, host);
    if (!host || counted.length === 0 || counted.length === sum.reads.length) return counted;
    const more = [...sum.fixed].filter((r) => {
      if (r.compared || !single(r) || !this.isEmpty(r) || !this.placeOf(r)) return false;
      const same = counted.filter((q) => q.left === r.left && q.right === r.right);
      return (
        same.some((q) => cells.takesAmount(q)) && !same.some((q) => cells.repeatsRead(q, host))
      );
    });
    return more.length === 0 ? counted : [...counted, ...more];
  }
}
