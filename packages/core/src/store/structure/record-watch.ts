// The formulas that would leave out a record inserted into the sheet filter (`filter-records.ts`).
//
// The edge rule of design D4 moves a reference that starts at the new row and keeps one that ends
// above it. So a total or a running balance can lose the new record with no error value. The
// standard gives no rule for an insert, so the store refuses these forms before it writes:
//
// - A range that ends directly above the new record, or starts directly below it. A range of one
//   record (`C2:C2`) counts too: it cannot grow at either end.
// - A single cell next to it, with a read of the next row in the same column, such as `C2+C3+C4`
//   or `SUM(C2:C3)+C4`, by the same rule.
// - Reads on both sides of the new record in one formula, with no range over both.
// - A record that reads one cell of a record on the other side of the new one: a running balance,
//   a comparison with the record before it, or the opening balance of a record.
// - A formula of the records that reaches the amounts on both sides of the new one through single
//   cells, in any number of columns between them: `G4=G3+F3`, `H4=G4+F4`, and `F4=C4-D4`.
// - A sum of single cells beside the list, in the rows of the records, that reads the first amount
//   at a new first record, or the last one directly above the new row: `H3=F2+F3+F4+F5` with
//   `F2=C2-D2` (`record-sums.ts`).
// - A total that takes most records through other sums, when no range of it takes the new one:
//   `H4=H2+H3` with `H2=F2` and `H3=F3+F4+F5`. It can be in the records, below them, or on another
//   sheet (`RecordTotals`).
// - Each of these sums and balances when the amount of a record beside the list is still missing:
//   `F2+SUM(F3:F5)` with an empty or typed `F2` (`amount-places.ts`).
// - Neighbor cells outside the records, also on another sheet, that read one record each, such as
//   the balance `B3=B2+Bank!C3` or, with the net amount `F3=C3-D3`, `B3=B2+Bank!F3`. Links to a
//   filled balance of the records count too: `A3=Bank!G2` and `A4=Bank!G3` with `G2=SUM(C$1:C2)`
//   can be opening balances.
// - One link to a balance of the records that is next to the new row and stays without it, such as
//   `B2=Bank!D3` for a new row 4, with `D3=SUM(C$1:C3)`. It can be the closing balance of row 3 or
//   the opening balance of the record after it, and nothing in the file shows which one it is.
//   With the newest record first, it is the balance below the new row (`RecordCells.leavesOut`).
// - A range that names, in each record, the records above it or below it, also when a total of the
//   formula takes the new record: `SUM(C$1:C$5)-SUM(C$1:C3)` in D4 (`record-ends.ts`). Outside the
//   records, such a cell can be an opening balance, so each repeated range next to the new row.
// - With the newest record first and a new first record, a link to the latest balance (`Bank!E2`).
//   It moves with its cell, so it would show the balance before the new record. A formula that
//   each record repeats, such as `F2=ROUND(E2,2)`, is no such link.
//
// These forms lose nothing, so they stay allowed:
//
// - A cumulative column (`SUM(C$2:C3)`, then `SUM(C$2:C4)`). Its range that ends above the new
//   record is right for its own row, and the range of its neighbor grows. A range from the header
//   row also grows. A column with the newest record first (`SUM(C2:C$5)`, then `SUM(C3:C$5)`) also
//   takes a new first record, because each older balance stays complete. The next range can be
//   below new rows whose balance is still empty, when most records hold the balance (`goesOn`).
//   So a user can add two records at one row, and fill the balance later.
// - A fixed value: one cell with a `$` row, such as the rate in `C3*$H$2`, unless it is a balance.
// - A summary beside the list in the rows of the records. In `H4=H2-H3`, the cells `H2` and `H3`
//   hold totals that take the new record. A link to the closing balance (`H2=E5`) reads one record
//   that is not the neighbor of its own row, or a balance that takes the new record.
// - A comparison (`C3-C2`) at the first record. No later record then reads across the new one.
//
// The checks cover the columns of the list (`ListScope`): the filter and the columns with data
// that touch it. They also cover the cells of any other column whose formula takes an amount of its
// own record (`record-cells.ts`), and the cells of such a column with no formula yet. They read the A1 references that the tokenizer gives. They do not
// see a position that a function computes (`OFFSET`, `INDIRECT`), an amount that is typed in a
// column that does not touch the list and that has no such formulas, or a total of copied cells.
//
// A row below the list is outside the filter. That insert is refused for a formula lower on the
// same sheet: a total of the records that ends directly above the new row, or a balance that goes
// on from the last record to the new row. Directly below the last record, it is also refused for a
// repeated balance that takes the row in only a part of its ranges (`record-ends.ts`).
//
// A sheet has one watch for each edit, and the watches share the formulas of the records. So the
// watch of the edited sheet comes first. It keeps what these formulas read and the reads next to
// the new row, so its size depends on the formulas that exist, never on the rows or columns that a
// range names.

import { MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import { cellKey, keyAddress } from '../workbook/sheet-index.ts';
import { placesOf } from './amount-places.ts';
import type { FilterRejectionCode } from './filter-records.ts';
import {
  formOfEnd,
  formsOf,
  holds,
  oneRow,
  outsideOf,
  recordReads,
  single,
  type Host,
  type RecordArea,
  type RecordCell,
  type RecordCells,
  type RecordRead,
  type RecordText,
} from './record-cells.ts';
import { RecordEnds } from './record-ends.ts';
import { comparesRecord, sumAtEnd, totalsOf } from './record-sums.ts';

/** Why a formula or a defined name refuses the edit of one record. */
export type RecordReferenceCode = Extract<
  FilterRejectionCode,
  'filter-range-start' | 'filter-range-end' | 'filter-record-chain' | 'filter-record-used'
>;

export interface RecordProblem {
  readonly code: RecordReferenceCode;
  readonly reason: string;
}

const START: RecordProblem = {
  code: 'filter-range-start',
  reason: 'a range starts directly below the new record, so it would leave it out',
};
const END: RecordProblem = {
  code: 'filter-range-end',
  reason: 'a range ends directly above the new record, so it would leave it out',
};
const CHAIN: RecordProblem = {
  code: 'filter-record-chain',
  reason: 'it reads single records next to the new row, so it would skip the new record',
};

const LINK: RecordProblem = {
  code: 'filter-record-chain',
  reason:
    'it links to a balance next to the new record, which leaves the record out; it can be an opening balance or a closing balance',
};

/** The refusal of a range next to the new row. A range of one record has no row to insert into. */
const edge = (r: RecordRead, problem: RecordProblem) => (oneRow(r) ? CHAIN : problem);
const NO_READS: ReadonlySet<RecordRead> = new Set();
/** One key for each different read, so a text that repeats a reference costs no more checks. */
const readKey = (top: number, bottom: number, { left, right }: RecordRead) =>
  `${top}:${bottom}:${left}:${right}`;
const byKey = (reads: readonly RecordRead[]) =>
  new Map(reads.map((r) => [readKey(r.top, r.bottom, r), r]));

/** Whether a formula below the list adds an amount of its row to the balance directly above it. */
const carries = (
  { row, col }: Host,
  all: readonly RecordRead[],
  amount: (r: RecordRead) => boolean
): boolean =>
  all.some((r) => single(r) && r.top === row - 1 && holds(r, col)) &&
  all.some((r) => single(r) && r.top === row && !holds(r, col) && amount(r));

/** A read of a record on the other side of the new one. */
interface Across {
  readonly read: RecordRead;
  readonly fixed: boolean;
  /** The two records are the neighbors of the new row. */
  readonly pair: boolean;
  /** The read record is next to the new row, or it is such a neighbor. */
  readonly beside: boolean;
}

/** A problem that waits for the other formulas of the sheet. */
interface Pending {
  readonly host: Host;
  readonly problem: RecordProblem;
  /** The read that a cell next to `host` has when the range is cumulative. That allows it. */
  readonly grown?: {
    readonly key: string;
    readonly below: boolean;
    readonly range: RecordRead;
    /** The end of the range that is next to the new row. */
    readonly end: 'top' | 'bottom';
  };
  /** It is a problem only when the read cell leaves out the new record (`omits`). */
  readonly across?: Across;
}

/** A cell outside the records that can add an amount with a `$` to the cell next to it. */
interface Running {
  readonly host: Host;
  /** The `$` cells that it reads near the new row. */
  readonly amounts: readonly RecordRead[];
  /** The cells of its own sheet that it reads, as keys. */
  readonly cells: ReadonlySet<number>;
}

/** A cell whose formula refuses the insert. */
interface Found {
  readonly host: Host;
  readonly problem: RecordProblem;
  /** It can be an opening balance, or a closing balance that is right without the new record. */
  readonly unclear?: boolean;
}

/** The checks of one insert against the formulas of one sheet, or against the defined names. */
export class RecordWatch {
  /** The row of the new record. */
  private readonly at: number;
  private readonly scope: RecordArea['scope'];
  /** Whether the formulas are on the edited sheet. */
  private readonly edited: boolean;
  /** The name of the edited sheet, which holds the filter. */
  readonly sheet: string;
  /** Reads next to the new row, by the cell that holds the formula. */
  private readonly near = new Map<number, Map<string, RecordRead>>();
  /** The cells outside the records that read a `$` cell beside the filter, near the new row. */
  private readonly running = new Map<number, Running>();
  private readonly pending: Pending[] = [];
  /** The formulas of the records. The watch of the edited sheet fills them for the other sheets. */
  private readonly cells: RecordCells;
  private readonly area: RecordArea;
  /** The formulas that read cells beside the filter, until each formula of the records is known. */
  private readonly later: { readonly all: readonly RecordRead[]; readonly host: Host }[] = [];
  /** The formulas of another sheet that read cells beside the list. */
  private readonly beside: { readonly host: Host; readonly all: readonly RecordRead[] }[] = [];
  /** The formulas that can read the latest balance, with these reads. */
  private readonly links: { readonly host: Host; readonly reads: readonly RecordRead[] }[] = [];
  /** The formulas that can link to a balance next to the new row, with these reads. */
  private readonly balances: { readonly host: Host; readonly reads: readonly RecordRead[] }[] = [];
  /** The ranges that mean each record above their cell, or each one below it. */
  private readonly ends: RecordEnds;
  /** The balances below the list that read the row above them. */
  private readonly carried = new Set<number>();

  constructor(at: number, cells: RecordCells, edited: boolean, sheet: string) {
    this.at = at;
    this.cells = cells;
    this.area = cells.area;
    this.scope = cells.area.scope;
    this.edited = edited;
    this.sheet = sheet;
    this.ends = new RecordEnds(at, cells, edited);
  }

  private inRecords(host: Host | undefined): boolean {
    const { top, bottom } = this.scope;
    return this.edited && host !== undefined && host.row >= top && host.row <= bottom;
  }

  /**
   * Why one formula refuses the insert, or undefined. `host` is its cell, before the edit.
   */
  check(
    given: readonly RecordRead[],
    host: Host | undefined,
    text: RecordText
  ): RecordProblem | undefined {
    const { at, scope } = this;
    const { inRows, inList, inFilter } = this.area;
    const inRecords = this.inRecords(host);
    const all =
      host && inRecords && scope.bottom > scope.top ? recordReads(given, host.row) : given;
    if (host && inRecords) {
      const fixed = this.cells.fixedValues(all, host);
      this.cells.add(host, all, fixed, text);
      if (at <= scope.bottom) this.keepAcross(host, all, fixed);
    } else if (host && this.edited) this.cells.addOutside(host, all);
    if (host && at <= scope.bottom + 1) this.ends.add(host, all, inRecords, text);
    if (host && !inRecords && at <= scope.bottom) this.keepRunning(host, all, text);
    // A row below the list is no record for another sheet or for a name, as in `judgeBelow`.
    const sums =
      !(host && this.edited) && at <= scope.bottom && all.some((r) => inRows(r) && !inFilter(r));
    if (sums && host) this.beside.push({ host, all });
    const sumLeft = () => sums && totalsOf(this.cells, at).leftOutBy(all);
    if (at <= scope.bottom) {
      const reads = all.filter((r) => this.cells.readsFirst(r));
      if (reads.length > 0 && host) this.links.push({ host, reads });
      // The formulas of the records are known before the first defined name. No `finish` follows
      // here, so a check that takes too many steps refuses the name.
      if (reads.length > 0 && !host)
        return (
          this.judge(all, host) ??
          (this.readsLatest(undefined, reads) || sumLeft() || this.cells.full ? CHAIN : undefined)
        );
    }
    // A record reads its own balance in its own row. Another cell can be an opening balance.
    const near = all.filter((r) => this.cells.nextToNew(r) && !(inRecords && r.top === host?.row));
    if (near.length > 0 && host) this.balances.push({ host, reads: near });
    if (near.length > 0 && !host && this.leavesOut(near)) return this.judge(all, host) ?? LINK;
    if (sums && !host)
      return this.judge(all, host) ?? (sumLeft() || this.cells.full ? CHAIN : undefined);
    if (!this.edited || !host) return this.judge(all, host);
    const waits =
      at > scope.bottom
        ? !all.every(inFilter)
        : all.some((r) => inRows(r) && (inRecords ? !inList(r) && !single(r) : !inFilter(r)));
    if (!waits) return this.judge(all, host);
    this.later.push({ all, host });
    return undefined;
  }

  /**
   * Whether a read is an amount of the records: a cell of the list, or one beside it that takes an
   * amount of its record. `omits`, `bothSides`, and `sumAtEnd` follow the single cells that a
   * record reads.
   */
  private isAmount(r: RecordRead, inRecords: boolean): boolean {
    const { inRows, inList } = this.area;
    return inList(r) || (inRows(r) && !(inRecords && single(r)) && this.cells.takesAmount(r));
  }

  /**
   * The reads that name the place of an amount beside the list that no formula holds yet, such as an
   * empty `F2` in `F2+SUM(F3:F5)` (`amount-places.ts`). `sumAtEnd` follows the single cells that a
   * record reads. An empty range over the new row takes the new amount, so it is no such read.
   */
  private placesIn(all: readonly RecordRead[], record?: Host): ReadonlySet<RecordRead> {
    const places = placesOf(this.cells);
    const { at } = this;
    const over = (r: RecordRead) => r.top < at && r.bottom >= at;
    if (!record) {
      const found = places.supported(all);
      return [...found].some(over) ? new Set([...found].filter((r) => !over(r))) : found;
    }
    const reads = all.filter((r) => !holds(r, record.col));
    if (reads.every((r) => single(r) || places.placeOf(r) === undefined)) return NO_READS;
    return new Set([...places.supported(reads)].filter((r) => !single(r) && !over(r)));
  }

  private judge(all: readonly RecordRead[], host: Host | undefined): RecordProblem | undefined {
    const { at, scope } = this;
    if (at > scope.bottom) return this.judgeBelow(all, host);
    const inRecords = this.inRecords(host);
    const first = at === scope.top;
    const fixed = this.cells.fixedValues(all, inRecords ? host : undefined);
    const places = this.placesIn(all, inRecords ? host : undefined);
    // The cells of its own column that a record reads are a balance or a summary (`omits`).
    const reads = all.filter(
      (r) =>
        ((this.isAmount(r, inRecords) || places.has(r)) &&
          !fixed.has(r) &&
          !(host && inRecords && single(r) && holds(r, host.col))) ||
        // A new first record changes no link to an older balance.
        (!inRecords && !first && r.top >= at - 2 && r.top <= at + 1 && this.cells.isBalance(r))
    );
    // The next cell can link to the next record, so one link to such a place waits for it.
    const links = inRecords
      ? []
      : all.filter(
          (r) =>
            single(r) &&
            !places.has(r) &&
            placesOf(this.cells).placeOf(r) === 'repeated' &&
            !fixed.has(r)
        );
    if (reads.length === 0) {
      if (host && links.length > 0) this.keep(host, links, inRecords);
      return undefined;
    }

    // A range over both sides holds the new record, so another read in its columns loses nothing.
    // The range that a filled balance subtracts from it is the exception (`record-ends.ts`).
    const loose = outsideOf(reads.filter((r) => r.top < at && r.bottom >= at));
    const above = first ? [] : reads.filter((r) => r.bottom === at - 1);
    const below = reads.filter((r) => r.top === at);
    if (above.length > 0 && below.length > 0 && [...above, ...below].some(loose))
      return above.some((r) => !oneRow(r)) ? END : below.some((r) => !oneRow(r)) ? START : CHAIN;
    // The first balance can add its record to a range that ends at the header: `SUM(C$1:C1)+C2`.
    const headed = outsideOf(all.filter((r) => first && r.bottom === at - 1 && !single(r)));
    if (below.some((r) => oneRow(r) && loose(r) && !headed(r))) return CHAIN;
    // A balance can add its record to a cumulative range that ends higher, above a row of text:
    // `SUM(C$1:C2)+C4`.
    if (host && inRecords && host.row >= at) {
      const cumulative = outsideOf(
        all.filter((r) => !single(r) && !r.fixed && r.top <= scope.top && r.bottom < at)
      );
      if (reads.some((r) => single(r) && r.top === host.row && loose(r) && !cumulative(r)))
        return above.some((r) => !oneRow(r) && loose(r)) ? END : CHAIN;
    }
    // The next range of a cumulative column has one more record: the row next to the new one.
    for (const r of above) {
      if (r.open === 'end') return END;
      if (single(r) || !loose(r)) continue;
      if (!host || (inRecords && host.row >= at)) return edge(r, END);
      const grown = { key: readKey(r.top, at, r), below: false, range: r, end: 'bottom' as const };
      this.pending.push({ host, problem: edge(r, END), grown });
    }
    for (const r of below) {
      if (r.open === 'start' || (r.open && first)) return START;
      if (single(r) || !loose(r)) continue;
      // With the newest record first, the cell below holds the balance without this record.
      const newest = first && inRecords && host?.row === at;
      if (!host || (first && !newest) || (inRecords && host.row < at)) return edge(r, START);
      const key = readKey(newest ? at + 1 : at - 1, r.bottom, r);
      const grown = { key, below: newest, range: r, end: 'top' as const };
      this.pending.push({ host, problem: edge(r, START), grown });
    }
    // A single record next to the new row, and a read of the record after it on the same side.
    const higher = outsideOf(reads.filter((r) => r.bottom === at - 2));
    const lower = outsideOf(reads.filter((r) => r.top === at + 1));
    const run =
      above.find((r) => oneRow(r) && loose(r) && !higher(r)) ??
      below.find((r) => oneRow(r) && loose(r) && !lower(r));
    if (run && !host) return CHAIN;
    // A later formula can lose the new record more directly, so it is named before this one.
    if (run && host && !(inRecords && comparesRecord(host, reads, run)))
      this.pending.push({ host, problem: CHAIN });
    if (host) this.keep(host, [...reads, ...links], inRecords);
    return undefined;
  }

  /**
   * The check of a row below the list. The filter does not take that row, so only a formula lower
   * on the edited sheet counts: a range or a sum that ends directly above the new row, or the
   * closing balance in the next row. A defined name has no position, so it does not count.
   */
  private judgeBelow(
    all: readonly RecordRead[],
    host: Host | undefined
  ): RecordProblem | undefined {
    const { at, scope } = this;
    if (!this.edited || !host || host.row <= scope.bottom) return undefined;
    const { left, right } = scope;
    const amount = (r: RecordRead) =>
      (r.left <= right && r.right >= left) || this.cells.isAmountColumn(r);
    if (carries(host, all, amount)) this.carried.add(cellKey(host.row, host.col));
    if (host.row < at) return undefined;
    const fixed = this.cells.fixedValues(all, undefined);
    const places = this.placesIn(all);
    const reads = all.filter((r) => (this.isAmount(r, false) || places.has(r)) && !fixed.has(r));
    const loose = outsideOf(reads.filter((r) => r.bottom >= at));
    const higher = outsideOf(reads.filter((r) => r.bottom === at - 2));
    for (const r of reads) {
      if (r.bottom !== at - 1 || r.open === 'start' || !loose(r)) continue;
      if (!single(r)) return edge(r, END);
      if ((host.row === at && holds(r, host.col)) || !higher(r)) return CHAIN;
    }
    return undefined;
  }

  /** The balance in the next row that goes on, row by row, from the last record of the list. */
  private carriedBelow(): Host | undefined {
    const { at, scope } = this;
    for (const key of this.carried) {
      const { row, col } = keyAddress(key);
      if (row !== at) continue;
      let from = at;
      while (from > scope.bottom && this.carried.has(cellKey(from, col))) from -= 1;
      if (from === scope.bottom) return { row, col };
    }
    return undefined;
  }

  /**
   * The first cell whose formula refuses the insert once each formula of the sheet is known, or
   * `links` when the links of the records take more steps than the checks have.
   */
  finish(): Found | 'links' | undefined {
    const found = this.find();
    return this.cells.full ? 'links' : found;
  }

  private find(): Found | undefined {
    for (const { all, host } of this.later) {
      const problem = this.judge(all, host);
      if (problem) return { host, problem };
    }
    const carried = this.carriedBelow();
    if (carried) return { host: carried, problem: CHAIN };
    for (const { host, problem, grown, across } of this.pending) {
      if (across && !this.omits(host, across) && !this.goesPast(host, across)) continue;
      const beside = grown?.below ? [this.readsAt(host.row + 1, host.col)] : this.neighbors(host);
      if (grown && (beside.some((reads) => reads?.has(grown.key)) || this.goesOn(host, grown)))
        continue;
      return { host, problem };
    }
    const { top, bottom } = this.scope;
    const between = this.edited && this.at > top && this.at <= bottom;
    const both = between ? this.cells.bothSides() : undefined;
    if (both) return { host: both, problem: CHAIN };
    const sum = this.edited && this.at <= bottom ? sumAtEnd(this.cells, this.at) : undefined;
    if (sum) return { host: sum, problem: CHAIN };
    for (const [key, reads] of this.near) {
      const host = keyAddress(key);
      if (this.inRecords(host)) continue;
      const neighbors = this.neighbors(host);
      for (const r of reads.values()) {
        // `r` is the later record of a pair on both sides of the new row, or next to it.
        const earlier = readKey(r.top - 1, r.top - 1, r);
        if (oneRow(r) && neighbors.some((n) => n.has(earlier))) return { host, problem: CHAIN };
      }
    }
    const running = this.runs();
    if (running) return { host: running, problem: CHAIN };
    const link = this.links.find(({ host, reads }) => this.readsLatest(host, reads));
    if (link) return { host: link.host, problem: CHAIN };
    const passed = this.ends.find();
    const total = passed ? undefined : this.totalLeft();
    if (total) return { host: total, problem: CHAIN };
    if (!passed) {
      const balance = this.balances.find(({ reads }) => this.leavesOut(reads));
      return balance && { host: balance.host, problem: LINK, unclear: true };
    }
    const { host, end, unclear } = passed;
    const problem = end === 'cells' ? CHAIN : end === 'top' ? START : END;
    if (!unclear) return { host, problem };
    const why = 'it can be an opening balance or a closing balance';
    return { host, problem: { ...problem, reason: `${problem.reason}; ${why}` }, unclear };
  }

  /** The first total that leaves out the new record through other sums (`RecordTotals`). */
  private totalLeft(): Host | undefined {
    if (!this.edited && this.beside.length === 0) return undefined;
    const totals = totalsOf(this.cells, this.at);
    if (!this.edited) return this.beside.find(({ all }) => totals.leftOutBy(all))?.host;
    const inside = this.at <= this.scope.bottom ? totals.inRecords() : undefined;
    return inside ?? totals.outsideRecords();
  }

  /** Whether a formula reads a balance that stays without the new record. */
  private leavesOut = (reads: readonly RecordRead[]) =>
    reads.some((r) => this.cells.leavesOut(r)) || this.cells.full;

  /** Keep the `$` cells of the list that a formula outside the records reads near the new row. */
  private keepRunning(host: Host, all: readonly RecordRead[], text: RecordText): void {
    const { at } = this;
    const amounts = all.filter(
      (r) => r.fixed && single(r) && r.top >= at - 2 && r.top <= at + 1 && this.area.inList(r)
    );
    if (amounts.length === 0) return;
    const own = this.edited
      ? all.filter(single).map((r) => ({ row: r.top, col: r.left }))
      : text.local();
    const cells = new Set(own.map((h) => cellKey(h.row, h.col)));
    this.running.set(cellKey(host.row, host.col), { host, amounts, cells });
  }

  /**
   * A balance outside the records that adds one `$` cell of the list in each step, such as
   * `A3=A2+Bank!$E$3` after `A2=A1+Bank!$E$2`. One cell of a column beside the filter can be a rate
   * (`fixedValues`), but a balance whose next cell takes the next record is a list of amounts.
   */
  private runs(): Host | undefined {
    const found = new Map<number, Host>();
    for (const { host, amounts, cells } of this.running.values()) {
      const { row, col } = host;
      for (const [r, c] of [
        [row - 1, col],
        [row + 1, col],
        [row, col - 1],
        [row, col + 1],
      ] as const) {
        const next = r < 0 || c < 0 ? undefined : this.running.get(cellKey(r, c));
        if (!next || !(cells.has(cellKey(r, c)) || next.cells.has(cellKey(row, col)))) continue;
        for (const a of amounts)
          if (next.amounts.some((b) => b.top === a.top - 1 && holds(b, a.left)))
            found.set(a.top, host);
      }
    }
    // The cell that reads the record below the new row is named first, as it skips the new one.
    return [this.at, this.at + 1, this.at - 1].map((row) => found.get(row)).find((h) => h);
  }

  /**
   * Whether the balance of a record goes on after records whose balance is still empty. Only the end
   * of the range that is in the row of its cell can be relative: `SUM(C$1:C3)` in row 3.
   */
  private goesOn(host: Host, { below, range, end }: NonNullable<Pending['grown']>): boolean {
    const { moving } = range;
    if (!this.inRecords(host) || !moving || range[end] !== host.row) return false;
    if (moving !== end && !oneRow(range)) return false;
    const form = formOfEnd(end, range, host.col);
    if (end === 'bottom') return this.cells.goesOn(host, form, 'below');
    return below ? this.cells.isFilled(form) : this.cells.goesOn(host, form, 'above');
  }

  /**
   * Whether a formula links to the latest balance of a list with the newest record first. The cells
   * that make the balance, and a formula that most records repeat, read their own record only.
   */
  private readsLatest(host: Host | undefined, reads: readonly RecordRead[]): boolean {
    const { cells } = this;
    const own = host && this.inRecords(host) ? cells.cellAt(host) : undefined;
    return reads.some((r) => {
      const other = cells.latestBalances(r).some((balance) => !own || !balance.has(own));
      return other && !(own && formsOf(r, own).some((form) => cells.isFilled(form)));
    });
  }

  /** Keep each read of one record on the other side of the new one. */
  private keepAcross(host: Host, all: readonly RecordRead[], fixed: ReadonlySet<RecordRead>): void {
    const { at } = this;
    const { before, after, second, top } = this.scope;
    const { row } = host;
    const first = at === top;
    for (const read of all) {
      const from = read.top;
      if (!oneRow(read) || !this.area.inRows(read)) continue;
      // A later record that reads the first one starts the balance there, below the new record.
      if (first ? from !== at || row === at : row >= at ? from >= at : from < at) continue;
      const pair = first
        ? row === second
        : row >= at
          ? row === after && from === before
          : row === before && from === after;
      const beside = first || pair || from === (row >= at ? at - 1 : at);
      const across = { read, fixed: fixed.has(read), pair, beside };
      this.pending.push({ host, problem: CHAIN, across });
    }
  }

  /**
   * Whether a record that reads another one across the new row leaves out the new record.
   *
   * - A balance does: the cell of its own record in the read column depends on it, and takes an
   *   amount of the record, or of the one next to it, also through other columns. Records can be
   *   between the two cells. So `E3=F2` with `F3=E3+C3` is a balance, and `D3=D2+C3` too. Only a
   *   total of the whole list is no balance: `H5=H2-E5` compares the total with a balance.
   * - Two balances that take turns are balances: `G3=H2+C3` with `H3=G2+C3`.
   * - Another read of its own column is a summary, or a balance with typed amounts (`D3=D2-50`).
   *   Outside the list it holds no payment. Beside the filter, a summary takes the new record.
   * - Between two neighbor records, a record that uses its own amount compares the two,
   *   and one that does not can be an opening balance. It is a link when the read cell takes the
   *   new record: `H4=E5` with `E5=SUM(C$1:C5)`.
   */
  private omits(host: Host, { read, fixed, pair, beside }: Across): boolean {
    const { cells } = this;
    const { inList, inFilter } = this.area;
    const cell = cells.cellAt(host)!;
    const turn = cells.reach(cells.formulasAt(host.row, read), true);
    const across = cells.formulasAt(read.top, read);
    const from = () => cells.reach(across, false);
    const next = pair || across.some((c) => cells.isNext(c, host.row));
    // The amount can be in the row of either record, or in a row next to one.
    const near = (c: RecordCell) =>
      cells.readsAmount(c, [c.row - 1, c.row, c.row + 1, ...(c === cell ? [read.top] : [])]);
    const balance = turn.cells.has(cell);
    const turns = (c: RecordCell) =>
      c.reads.some((r) => r.top === read.top && holds(r, host.col) && !c.fixed.has(r));
    if (!balance && [...turn.cells].some(turns) && [cell, ...turn.cells].some(near)) return true;
    if (balance && [...turn.cells].some(near)) {
      // A check of the total uses a balance that takes the new record. A payment does not, also
      // when it comes through a column outside the list. The balance can have several columns.
      const loop = new Set(
        [...turn.cells].filter((c) => c === cell || cells.reach([c], true).cells.has(cell))
      );
      const checks = () =>
        [...loop].every((c) =>
          c.reads.every((r) => {
            const read = cells.formulasAt(r.top, r);
            if (holds(r, c.col) || read.some((f) => loop.has(f))) return true;
            const { own, takes } = cells.reach(read, false);
            return inList(r) ? takes : !own;
          })
        );
      const total = next && !checks() ? undefined : from();
      return !total?.whole || [...total.cells].some(near);
    }
    if (holds(read, host.col))
      return beside && inList(read) && (inFilter(read) || !cells.reach([cell], false).takes);
    if (this.at === this.scope.top || !next) return false;
    if (fixed || !inList(read))
      return across.some((c) => cells.rangesOf(c).ranged) && !from().takes;
    return cell.own || !from().takes;
  }

  /**
   * Whether a balance across the new row waits for the amount of its record, which `omits` does not
   * see: `G3=G2+F3` with an empty `F3`. The other records show the form: `G4=G3+F4` with `F4=C4-D4`.
   */
  private goesPast(host: Host, { read }: Across): boolean {
    const { cells } = this;
    const places = placesOf(cells);
    const balance = cells.reach(cells.formulasAt(host.row, read), true).cells;
    if (!balance.has(cells.cellAt(host)!)) return false;
    const waits = (c: RecordCell) =>
      c.reads.some(
        (r) =>
          r.top === c.row &&
          !holds(r, c.col) &&
          !c.fixed.has(r) &&
          places.placeOf(r) === 'repeated' &&
          formsOf(r, c).some((form) => cells.countOf(form) > 1)
      );
    return [...balance].some(waits) && !cells.reach(cells.formulasAt(read.top, read), false).whole;
  }

  /** Keep the reads that `finish` compares: single records only for a cell outside the records. */
  private keep(host: Host, reads: readonly RecordRead[], inRecords: boolean): void {
    const { at } = this;
    const kept = reads.filter((r) =>
      single(r) || (oneRow(r) && !inRecords)
        ? !inRecords && r.top >= at - 2 && r.top <= at + 1
        : r.bottom === at || r.top === at - 1 || r.top === at + 1
    );
    if (kept.length > 0) this.near.set(cellKey(host.row, host.col), byKey(kept));
  }

  private readsAt(row: number, col: number): ReadonlyMap<string, RecordRead> | undefined {
    return row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS
      ? undefined
      : this.near.get(cellKey(row, col));
  }

  /** The reads of the cells above, below, left, and right of a cell. */
  private neighbors({ row, col }: Host): readonly ReadonlyMap<string, RecordRead>[] {
    return [
      this.readsAt(row - 1, col),
      this.readsAt(row + 1, col),
      this.readsAt(row, col - 1),
      this.readsAt(row, col + 1),
    ].filter((reads) => reads !== undefined);
  }
}
