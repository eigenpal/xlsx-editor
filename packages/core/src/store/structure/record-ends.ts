// The repeated ranges that disagree about a new row of the sheet filter (`record-watch.ts`).
//
// A balance can take the records on its other side from a total. With the newest record first, D4
// holds `SUM(C$1:C$5)-SUM(C$1:C3)`. The end `C3` has a relative row (`A1-relative-row`, ECMA-376
// Part 1, 18.17.2.3.1), so the filled column names in each row the records above it. An insert at
// row 4 puts the new record above this cell too. But the edge rule of design D4 keeps the end at C3,
// and the total takes the new amount. So the balance of an older record would change.
//
// The other checks leave out a range next to the new row when another range of the formula takes
// the row. For a total less one group that is right. These checks run after them, so they add a
// refusal and never change one. They read only what a filled column or row repeats, never what one
// formula could mean. A `step` is the same range in the next cell, with one end one row further.
//
// The near end. The end that steps is next to the new row:
//
// - In a record, the range covers each record up to its own row, and the new row is between them.
//   One relative row shows it, or a step in the cell above or below. An opening balance
//   (`SUM(C$1:C1)` in D2) adds these records, and a balance with the newest record first subtracts
//   them. Both must follow.
// - A range that ends in its own row (`SUM(C$1:C$5)-SUM(C$1:C2)+C2` in D2) already has the row of
//   the cell as its limit, so it stays right.
// - Outside the records, no row says which record a cell is for. `SUM(Bank!C$2:C3)` can be the
//   closing balance of row 3 or the opening balance of row 4, and only the second one needs the new
//   record. The two have the same text. A header, a label, an empty cell, or the end of the column
//   does not tell them apart: a label can be a date or a month that the new record has too. So each
//   such cell refuses the insert, also for a range that starts inside the list. One `$` row or a
//   step in the next cell shows it. A total less a range with two `$` or none is a total less one
//   group.
//
// The far end. The new row is above the first record, or directly below the last one:
//
// - One range or total takes the new row, and one that stops at that end of the list does not:
//   `SUM(C$1:C$5)-SUM(C$2:C3)` at row 2, or `SUM(C$1:C$5)-SUM(C3:C$6)` at row 6.
// - Single cells can list the records in place of a range: `SUM(C$1:C$5)-C2-C3`.
// - When each range takes the row, it counts as the next record in each balance, and when none does,
//   each balance keeps its value. So `SUM(C$1:C$30)-SUM(C$1:C3)` takes a row below the list.
//
// The total can be in a cell, on the edited sheet or on the sheet of the balance. The work depends
// on the reads of the formulas that exist, never on the rows of a range.

import { cellKey } from '../workbook/sheet-index.ts';
import {
  holds,
  outsideOf,
  single,
  type Host,
  type RecordCells,
  type RecordRead,
  type RecordText,
  type TotalRole,
} from './record-cells.ts';

type Side = 'top' | 'bottom';

/** A cell whose formula leaves out the new record, and how. */
export interface PassedRange {
  readonly host: Host;
  /** The end of its range that is next to the new row, or `cells` when it lists single cells. */
  readonly end: Side | 'cells';
  /** It is outside the records, so it can be an opening or a closing balance. */
  readonly unclear?: boolean;
}

/** What one cell reads, for the checks of the cell and of its neighbors. */
interface Kept {
  readonly host: Host;
  readonly inRecords: boolean;
  readonly all: readonly RecordRead[];
  /** The ranges, without a range over the column of the record itself. */
  readonly ranges: readonly RecordRead[];
  /** The single cells of its own sheet that it reads, when that is not the edited sheet. */
  readonly local: readonly Host[];
  keys?: ReadonlySet<string>;
}

/** A cell with a total that a formula reads, with what the total does with the new row. */
interface TotalCell {
  readonly key: string;
  readonly role: TotalRole;
  /** The cell, when it is on the sheet of the formula. */
  readonly host: Host | undefined;
}

const keyOf = (r: RecordRead, end?: Side, by = 0) =>
  `${r.top + (end === 'top' ? by : 0)}:${r.bottom + (end === 'bottom' ? by : 0)}:${r.left}:${r.right}`;
const stepsOf = (r: RecordRead, end: Side) => [keyOf(r, end, -1), keyOf(r, end, 1)];
const localKey = ({ row, col }: Host) => `@${cellKey(row, col)}`;
const keysOf = (k: Kept): ReadonlySet<string> =>
  (k.keys ??= new Set([...k.all.map((r) => keyOf(r)), ...k.local.map(localKey)]));
const other = (end: Side): Side => (end === 'top' ? 'bottom' : 'top');

/** The checks of the formulas of one sheet. Add each formula first, then call `find`. */
export class RecordEnds {
  private readonly at: number;
  private readonly cells: RecordCells;
  /** Whether the formulas are on the edited sheet. */
  private readonly edited: boolean;
  /** The end of the list where the new row is, at the first record or directly below the last. */
  private readonly far: Side | undefined;
  /** The cells with a range next to the new row. In the records, only rows near it count. */
  private readonly kept = new Map<number, Kept>();
  /** The totals in the cells of this sheet, when it is not the edited sheet. */
  private readonly totals = new Map<number, TotalRole>();
  /** The cells that read single records and a total, at an end of the list. */
  private readonly lists: Kept[] = [];

  constructor(at: number, cells: RecordCells, edited: boolean) {
    this.at = at;
    this.cells = cells;
    this.edited = edited;
    const { top, bottom } = cells.area.scope;
    this.far = at === top ? 'top' : at === bottom + 1 ? 'bottom' : undefined;
  }

  /**
   * Keep what one formula reads. A record does not read its own column as an amount. `text` gives
   * the cells of its own sheet, for a sheet that is not the edited one.
   */
  add(host: Host, all: readonly RecordRead[], inRecords: boolean, text: RecordText): void {
    const { at, far } = this;
    const { before = at, after = at } = this.cells.area.scope;
    if (all.length === 0) return;
    const ranges = all.filter((r) => !single(r) && !r.open && !(inRecords && holds(r, host.col)));
    if (!this.edited) {
      const link = all.length === 1 && single(all[0]!) ? this.cells.totalAt(all[0]!) : undefined;
      const role = this.cells.roleOf(ranges) ?? link;
      if (role) this.totals.set(cellKey(host.row, host.col), role);
    }
    const lists = far !== undefined && all.some(single);
    const near = ranges.some(
      (r) =>
        Math.abs(r.bottom - at + 1) <= 1 ||
        Math.abs(r.top - at) <= 1 ||
        (far !== undefined && this.takes(r))
    );
    const close = near && (!inRecords || far || (host.row >= before - 1 && host.row <= after + 1));
    if (!lists && !close) return;
    const kept: Kept = { host, inRecords, all, ranges, local: text.local() };
    if (close) this.kept.set(cellKey(host.row, host.col), kept);
    if (lists) this.lists.push(kept);
  }

  /**
   * The first cell that leaves out the new record, after each formula is known. An `unclear` cell
   * comes last, because it can be right.
   */
  find(): PassedRange | undefined {
    let unclear: PassedRange | undefined;
    for (const kept of this.kept.values()) {
      const near = this.nearEnd(kept);
      const passed = near?.unclear ? this.farEnd(kept) : (near ?? this.farEnd(kept));
      if (passed) return passed;
      unclear ??= near;
    }
    return this.listed() ?? unclear;
  }

  private takes = (r: RecordRead) => r.top < this.at && r.bottom >= this.at;

  /** Whether a range is in the columns of the list, or of cells that take an amount (`F2=C2-D2`). */
  private isAmount(r: RecordRead): boolean {
    const { left, right } = this.cells.area.scope;
    return (r.left <= right && r.right >= left) || this.cells.isAmountColumn(r);
  }

  /** The cells that a formula reads and that hold a total of the list. */
  private totalsOf({ all, local }: Kept): readonly TotalCell[] {
    return [
      ...all.filter(single).flatMap((r) => {
        const role = this.cells.totalAt(r);
        const host = this.edited ? { row: r.top, col: r.left } : undefined;
        return role ? [{ key: keyOf(r), role, host }] : [];
      }),
      ...local.flatMap((host) => {
        const role = this.totals.get(cellKey(host.row, host.col));
        return role ? [{ key: localKey(host), role, host }] : [];
      }),
    ];
  }

  /** The cells next to a cell in the fill. In a record: only in its column. */
  private besides({ host: { row, col }, inRecords }: Kept): readonly Kept[] {
    const at = (r: number, c: number) => {
      const next = r < 0 || c < 0 ? undefined : this.kept.get(cellKey(r, c));
      return next ? [next] : [];
    };
    const down = [...at(row - 1, col), ...at(row + 1, col)];
    return inRecords ? down : [...down, ...at(row, col - 1), ...at(row, col + 1)];
  }

  /** A range that means each record on one side, and that stops next to the new row there. */
  private nearEnd(kept: Kept): PassedRange | undefined {
    const { host, inRecords, ranges } = kept;
    const { at } = this;
    const { top, bottom } = this.cells.area.scope;
    const own = keysOf(kept);
    let taking: readonly string[] | undefined;
    const totals = () =>
      (taking ??= [
        ...ranges.filter(this.takes).map((r) => keyOf(r)),
        ...this.totalsOf(kept).flatMap(({ key, role }) => (role === 'takes' ? [key] : [])),
      ]);
    for (const r of ranges) {
      if (this.takes(r)) continue;
      const end = r.bottom < at ? 'bottom' : 'top';
      // In a record, a group that starts or ends inside the list is no list of each record on one
      // side.
      const lists = end === 'bottom' ? r.top <= top : r.bottom >= bottom;
      const beside = end === 'bottom' ? r.bottom === at - 1 : r.top === at;
      if (!(inRecords ? lists && this.reaches(host, r, end) : beside) || !this.isAmount(r))
        continue;
      const steps = stepsOf(r, end).filter((key) => !own.has(key));
      // A range that the next cell holds too is a total, and another range of that cell steps.
      const filled = this.besides(kept).some((next) => {
        const keys = keysOf(next);
        return !keys.has(keyOf(r)) && steps.some((key) => keys.has(key));
      });
      // Below the list, a record is wrong only when its total or the cell above takes the row. A
      // cell outside the records that ends there holds the whole list, and the row is no record.
      if (inRecords) {
        if (filled || (r.moving === end && (at <= bottom || totals().length > 0)))
          return { host, end };
        continue;
      }
      if ((filled || r.moving !== undefined) && (at <= bottom || end === 'top'))
        return { host, end, unclear: true };
    }
    return undefined;
  }

  /**
   * At an end of the list: a range or a total that takes the new row, with one that stops there. One
   * of the two steps at its other end, and the other one is the same in the next cell.
   */
  private farEnd(kept: Kept): PassedRange | undefined {
    const { far, at } = this;
    if (!far) return undefined;
    const { host, inRecords, ranges } = kept;
    const { top, bottom } = this.cells.area.scope;
    const ending = ranges.filter(
      (r) => r.moving !== far && (far === 'top' ? r.top === at : r.bottom === at - 1)
    );
    // Most formulas of a long list have no range that ends here, and no cell that can be a total.
    if (ending.length === 0 && kept.local.length === 0 && !kept.all.some(single)) return undefined;
    const taking = ranges.filter((r) => this.takes(r) && this.isAmount(r));
    const totals = this.totalsOf(kept);
    const counts = totals.filter((t) => t.role === 'takes');
    if (taking.length === 0 && counts.length === 0) return undefined;
    const outside = outsideOf(taking);
    const stops = ending.filter((r) => this.isAmount(r) && (counts.length > 0 || !outside(r)));
    const lists = stops.filter((r) => r.top <= top && r.bottom >= bottom);
    const stopped = taking.length > 0 ? totals.find((t) => t.role === 'stops') : undefined;
    if (stops.length === 0 && !stopped) return undefined;
    const own = keysOf(kept);
    const steps = (r: RecordRead, end: Side) => stepsOf(r, end).filter((key) => !own.has(key));
    const partSteps = stops.flatMap((r) => steps(r, other(far)));
    const takingSteps = taking.flatMap((r) => [...steps(r, 'top'), ...steps(r, 'bottom')]);
    const takingKeys = [...taking.map((r) => keyOf(r)), ...counts.map((t) => t.key)];
    const listKeys = [...lists.map((r) => keyOf(r)), ...(stopped ? [stopped.key] : [])];
    // One relative row shows the fill. In a record, it follows the row of the cell.
    const follows = (r: RecordRead) =>
      r.moving !== undefined && (!inRecords || Math.abs(r[r.moving] - host.row) <= 1);
    const repeated =
      stops.some(follows) ||
      (listKeys.length > 0 && taking.some(follows)) ||
      this.besides(kept).some((next) => {
        const has = (key: string) => keysOf(next).has(key);
        return (
          (partSteps.some(has) && takingKeys.some(has)) ||
          (listKeys.some(has) && takingSteps.some(has))
        );
      });
    if (!repeated) return undefined;
    // The total is at fault when it stops at the list, so the refusal names it when it can.
    return { host: (stops.length === 0 && stopped?.host) || host, end: far };
  }

  /**
   * At an end of the list: a column of formulas that list single records from that end, one more in
   * each next cell, with a total that takes the new row. More than half of the records must have
   * one. Two such cells in a list of two records can compare them, so they do not count.
   */
  private listed(): PassedRange | undefined {
    const { far } = this;
    const { data, records } = this.cells.area.scope;
    if (!far || records < 3) return undefined;
    const columns = new Map<
      string,
      { readonly host: Host; readonly rows: ReadonlySet<number> }[]
    >();
    for (const kept of this.lists) {
      const byCol = new Map<number, Set<number>>();
      for (const r of kept.all) {
        if (!single(r) || r.left !== r.right || !this.isAmount(r)) continue;
        const rows = byCol.get(r.left);
        if (rows) rows.add(r.top);
        else byCol.set(r.left, new Set([r.top]));
      }
      if (byCol.size === 0) continue;
      const counts =
        kept.ranges.some((r) => this.takes(r) && this.isAmount(r)) ||
        this.totalsOf(kept).some((t) => t.role === 'takes');
      if (!counts) continue;
      for (const [col, rows] of byCol) {
        const key = `${kept.host.col}:${col}`;
        const list = columns.get(key);
        if (list) list.push({ host: kept.host, rows });
        else columns.set(key, [{ host: kept.host, rows }]);
      }
    }
    for (const [key, list] of columns) {
      if (list.length < 2 || list.length * 2 <= records) continue;
      const edge = data.get(Number(key.split(':')[1]));
      const first = far === 'top' ? edge?.below : edge?.above;
      const bySize = [...list].sort((a, b) => a.rows.size - b.rows.size);
      const nested = bySize.every(({ rows }, k) => {
        const smaller = bySize[k - 1]?.rows;
        if (first === undefined || !rows.has(first)) return false;
        return (
          !smaller || (rows.size === smaller.size + 1 && [...smaller].every((r) => rows.has(r)))
        );
      });
      if (nested) return { host: list[0]!.host, end: 'cells' };
    }
    return undefined;
  }

  /**
   * Whether the new row is between the record `row` and a range, with no other amount between them.
   * The range then covers each record on that side. An empty row has no amount to cover.
   */
  private reaches({ row }: Host, r: RecordRead, end: Side): boolean {
    const { at } = this;
    const { top, bottom, before, after, data } = this.cells.area.scope;
    const { above, below } = (r.left === r.right ? data.get(r.left) : undefined) ?? {
      above: before,
      below: after,
    };
    return end === 'bottom'
      ? row >= at && r.bottom >= (above ?? top - 1) && (below ?? row) >= row
      : row < at && r.top <= (below ?? bottom + 1) && (above ?? row) <= row;
  }
}
