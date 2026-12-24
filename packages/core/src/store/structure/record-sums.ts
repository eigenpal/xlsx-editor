// The sums of single cells beside the sheet filter that stop at a new row (`record-watch.ts`).
//
// A list can hold an amount outside its columns: the net amount `F2=C2-D2`, with an empty column E
// next to the filter A1:D5. A total in the rows of the records can add these cells one by one:
// `H3=F2+F3+F4+F5`. Each reference names one cell (A1 style, ECMA-376 Part 1, 18.17.2.3.1), so the
// text cannot grow (`x:f`, `CT_CellFormula`, 18.3.1.40). Inside the list, `RecordCells.bothSides`
// finds such a total. But a new first record has no amount above it, and a new row below the last
// amount has none below it. There, this check finds a formula that reads the amount next to the new
// row and one more amount of the same column.
//
// Nothing in the file tells a total from another sum of records, so these forms stay allowed:
//
// - A comparison of a record with the record next to it, such as `F3-F2` in row 3.
// - A sum that the next record repeats for its own row, such as `F2+F3` in H3 and `F3+F4` in H4.
// - A balance that most records repeat, such as `F2+SUM(F3:F$6)` in H2.
// - A balance that each record lists cell by cell from its own row: `F2+F3+F4` in H2 and `F3+F4` in
//   H3 with the newest record first. The new record is not in the balance of an older one.
//
// The amount next to the new row can still be missing: `F2` is empty, or it holds a typed value, and
// `F3=C3-D3` is the first formula. `H3=F2+SUM(F3:F5)` names the cell of that record, so it is a part of
// the total, and the row above it moves it down with no sign. Such a cell counts only when the same
// formula takes an amount of its column too (`amount-places.ts`).
//
// A total can also add other sums of the records: `H4=H2+H3` with `H2=F2` and `H3=F3+F4+F5`. There,
// no formula reads two amounts next to the new row. `RecordTotals` follows the cells of a total to
// the records that it takes, for a total in the records, below them, or on another sheet.
//
// The work depends on the reads of the formulas that exist, and each read of a check is a step.

import { cellKey } from '../workbook/sheet-index.ts';
import { placesOf, type AmountPlaces } from './amount-places.ts';
import {
  holds,
  meets,
  oneRow,
  single,
  type Host,
  type ListScope,
  type OutsideCell,
  type RecordCell,
  type RecordCells,
  type RecordRead,
} from './record-cells.ts';

const sameColumns = (a: RecordRead, b: RecordRead) => a.left <= b.right && a.right >= b.left;
const keyOf = (r: RecordRead, top = 0, bottom = top) =>
  `${r.top + top}:${r.bottom + bottom}:${r.left}:${r.right}`;

/**
 * Whether a record compares itself with the record next to it, such as `C3-C2` in row 3. `run` is
 * the read next to the new row. A sum of the same two cells is a total, so it is no comparison.
 */
export function comparesRecord(host: Host, reads: readonly RecordRead[], run: RecordRead): boolean {
  const same = reads.filter((r) => sameColumns(r, run));
  return (
    same.some((r) => r.top === host.row) &&
    same.every((r) => single(r) && Math.abs(r.top - host.row) <= 1) &&
    new Set(same.map((r) => r.top)).size === 2 &&
    same.some((r) => r.compared)
  );
}

/** The read of one cell. */
const readOf = ({ row, col }: Host): RecordRead => ({
  top: row,
  bottom: row,
  left: col,
  right: col,
});

/** The cells and the ranges that a formula adds, without its fixed values. */
const partsOf = (cells: RecordCells, cell: RecordCell): readonly RecordRead[] => [
  ...placesOf(cells).countedReads(cell, cell),
  ...cell.ranges,
];

/**
 * Whether the sum `next`, `by` rows from the sum `own`, has the same text for its own row: with each
 * row moved (`window`), or with one end of a range kept, such as `SUM(F3:F$6)` and then
 * `SUM(F4:F$6)` (`balance`). The last such range can start below the records.
 */
function follows(
  { bottom }: ListScope,
  own: readonly RecordRead[],
  next: readonly RecordRead[],
  by: number
): 'window' | 'balance' | undefined {
  const known = new Set(next.map((r) => keyOf(r)));
  const found = new Set<string>();
  let form: 'window' | 'balance' = 'window';
  for (const r of own) {
    const moved = keyOf(r, by);
    if (single(r) ? !r.fixed && known.has(moved) : known.has(moved)) {
      found.add(moved);
      continue;
    }
    if (single(r)) return undefined;
    form = 'balance';
    const key = [keyOf(r, by, 0), keyOf(r, 0, by)].find((k) => known.has(k));
    if (key) found.add(key);
    else if (r.top + by <= bottom) return undefined;
  }
  return found.size === known.size ? form : undefined;
}

/**
 * Whether the records repeat the sum of `cell` for their own row, or list their balance so. A total
 * that is copied down does not count: the next cell then takes no amount that the total leaves out.
 */
function repeats(
  cells: RecordCells,
  cell: RecordCell,
  own: readonly RecordRead[],
  run: RecordRead
): boolean {
  const filled = (r: RecordRead) => cells.repeatsRead(r, cell);
  // The next records with an amount in the column, so an empty row between two records is no end.
  const amount = cells.formulasAt(cell.row, run)[0];
  const rows = amount ? cells.nextRows(amount) : [cell.row - 1, cell.row + 1];
  for (const row of rows) {
    const next = row === undefined ? undefined : cells.cellAt({ row, col: cell.col });
    if (!next) continue;
    const by = next.row - cell.row;
    const parts = partsOf(cells, next);
    cells.spend(parts.length);
    const reads = parts.filter((r) => sameColumns(r, run));
    const form = follows(cells.area.scope, own, reads, by);
    if (form === 'balance' && own.every((r) => !single(r) || filled(r))) return true;
    if (form === 'window') {
      const ends = reads.map((r) => (by > 0 ? r.bottom : r.top));
      const top = ends.reduce((a, b) => (by > 0 ? Math.max(a, b) : Math.min(a, b)));
      if (cells.takesAmount({ ...run, top, bottom: top })) return true;
    }
    // The balance of the next record is the same list without the amount of this record.
    if (cell.row !== run.top || run.fixed || !filled(run)) continue;
    const rest = new Set(own.map((r) => keyOf(r)));
    rest.delete(keyOf(run));
    const known = new Set(reads.map((r) => keyOf(r)));
    if (known.size === rest.size && [...rest].every((key) => known.has(key))) return true;
  }
  return false;
}

/** The columns whose first amount is at the new row, or whose last one is directly above it. */
function endsOf({ data }: ListScope, at: number): ReadonlyMap<number, number> {
  const ends = new Map<number, number>();
  for (const [col, { above, below }] of data)
    if (above === undefined && below === at) ends.set(col, at);
    else if (below === undefined && above === at - 1) ends.set(col, at - 1);
  return ends;
}

/**
 * The columns with data on one side of the new row only, with the row next to it on that side. The
 * cell there can be empty: a total that names it still reads up to the new row.
 */
function sidesOf({ data }: ListScope, at: number): ReadonlyMap<number, number> {
  const ends = new Map<number, number>();
  for (const [col, { above, below }] of data)
    if (above === undefined) ends.set(col, at);
    else if (below === undefined) ends.set(col, at - 1);
  return ends;
}

/**
 * The first formula of the records that adds amounts beside the list one by one and leaves out a
 * new record at the row `at`: above the first amount of the column, or below the last one. Call it
 * when each formula of the records is known.
 */
export function sumAtEnd(cells: RecordCells, at: number): RecordCell | undefined {
  const { inList, scope } = cells.area;
  const edges = endsOf(scope, at);
  const places = placesOf(cells);
  for (const cell of cells.all()) {
    const seen = new Set<string>();
    let parts: readonly RecordRead[] | undefined;
    let missing: ReadonlySet<RecordRead> | undefined;
    for (const run of cell.reads) {
      if (cells.full) return undefined;
      if (!single(run) || (run.top !== at && run.top !== at - 1) || holds(run, cell.col)) continue;
      // The other checks read a cell of the list, unless a `$` makes it a fixed value.
      if ((inList(run) && !cell.fixed.has(run)) || seen.has(keyOf(run))) continue;
      seen.add(keyOf(run));
      const first = run.top === at;
      let down = first;
      let ends: readonly Host[] = cells
        .formulasAt(run.top, run)
        .filter((c) => edges.get(c.col) === c.row && cells.takesAmount(readOf(c)));
      const place = ends.length === 0 && places.placeOf(run) !== undefined;
      if (ends.length === 0 && !place) continue;
      parts ??= partsOf(cells, cell);
      cells.spend(parts.length);
      if (place) {
        missing ??= places.supported(parts.filter((r) => !holds(r, cell.col)));
        if (!missing.has(run)) continue;
        ends = [{ row: run.top, col: run.left }];
        // With amounts on both sides, the new row is between this cell and the ones across it.
        const edge = scope.data.get(run.left);
        down = first ? edge?.above === undefined : edge?.below !== undefined;
      }
      const own = parts.filter((r) => sameColumns(r, run));
      // A single fixed value is no part of a sum, and a range over the new row takes the record.
      if (!own.includes(run) || own.some((r) => r.top < at && r.bottom >= at)) continue;
      const more = own.some((r) =>
        down
          ? r.top > run.top && ends.some((c) => cells.isNext(c, r.top))
          : r.bottom < run.top && ends.some((c) => cells.isNext(c, r.bottom))
      );
      if (more && !comparesRecord(cell, own, run) && !repeats(cells, cell, own, run)) return cell;
    }
  }
  return undefined;
}

const known = new WeakMap<RecordCells, RecordTotals>();

/**
 * The totals of the records for the watches of one edit. Call it when each formula of the records
 * is known.
 */
export function totalsOf(cells: RecordCells, at: number): RecordTotals {
  let totals = known.get(cells);
  if (!totals) known.set(cells, (totals = new RecordTotals(cells, at)));
  return totals;
}

/** The records that a formula takes, through single cells and through ranges. */
interface Cover {
  /** The rows of the records, as separate spans in order. */
  readonly spans: readonly Span[];
  /** A range takes the new record. */
  readonly takes: boolean;
  /** It reads up to the new row at an end of a column: an amount, or the cell of one (`places`). */
  readonly end: boolean;
  /** It takes the first amount at the new row, or the last one directly above it. */
  readonly strict: boolean;
  /** The columns beside the list whose amounts it takes. */
  readonly columns: ReadonlySet<number>;
  /** The cells that count as an amount only in a total that takes an amount of their column. */
  readonly places: readonly RecordRead[];
  /** The rows of `spans` without the ones that only such cells give. */
  readonly amounts: readonly Span[];
}
type Span = readonly [top: number, bottom: number];

const NO_COLUMNS: ReadonlySet<number> = new Set();
const NONE: Cover = {
  spans: [],
  takes: false,
  end: false,
  strict: false,
  columns: NO_COLUMNS,
  places: [],
  amounts: [],
};

/** What a formula reads itself, before the formulas that it reads. */
interface Reads extends Cover {
  readonly next: readonly RecordCell[];
  /**
   * It names an amount that the other checks leave out: a `$` cell of the list that looks like a
   * fixed value, or an empty `$` cell of a column whose amounts it adds, such as the next record.
   */
  readonly unread: boolean;
}

/** The parts of a formula that the checks need. A formula outside the records has no `host`. */
type Sum = Pick<RecordCell, 'reads' | 'ranges' | 'fixed'> & { readonly host?: RecordCell };

function joined(spans: readonly Span[]): readonly Span[] {
  if (spans.length < 2) return spans;
  const out: [number, number][] = [];
  for (const [top, bottom] of [...spans].sort((a, b) => a[0] - b[0])) {
    const last = out.at(-1);
    if (last && top <= last[1] + 1) last[1] = Math.max(last[1], bottom);
    else out.push([top, bottom]);
  }
  return out;
}

/**
 * The most cells outside the records that the check of one edit follows from sum to sum. A sheet
 * with more links keeps the outcome of the other checks. So a large calculation below the list
 * costs little and does not refuse the insert.
 */
const MAX_OUTSIDE_STEPS = 200_000;

const countOf = (spans: readonly Span[]) =>
  spans.reduce((n, [top, bottom]) => n + bottom - top + 1, 0);

/**
 * The totals that take the records through other sums, and that no range extends. The amounts can
 * be in more than one cell before the total: `H2=F2`, `H3=F3+F4+F5`, and `H4=H2+H3`. No cell but
 * the last one is a total, and the cell next to the new row reads one record only.
 *
 * A total takes more than half of the records with data. A smaller sum can be one group. These
 * forms are no such total:
 *
 * - A formula that most records repeat for their own row, such as a running balance `H3=H4+F3`.
 *   The checks of a balance decide on it (`RecordWatch.omits`, `RecordWatch.readsLatest`).
 * - The forms that `sumAtEnd` takes, and a comparison of two neighbor records through copies.
 * - A formula that also reads a range over the new row.
 *
 * Each formula is read once. The rows of a formula are spans, so a total of a long list is short.
 */
class RecordTotals {
  private readonly cells: RecordCells;
  private readonly places: AmountPlaces;
  private readonly at: number;
  private readonly ends: ReadonlyMap<number, number>;
  private readonly sides: ReadonlyMap<number, number>;
  private readonly covers = new Map<RecordCell, Cover>();
  /** The formulas that read other records, and that most records do not repeat. */
  private readonly linked = new Set<RecordCell>();
  /** The columns beside the list with such a formula, where at most half of the records have their own. */
  private readonly sums: readonly number[];
  private readonly starts: readonly RecordCell[];
  private found: RecordCell | undefined;
  private readonly outside = new Map<OutsideCell, Cover>();
  private outsideSteps = 0;
  /** The formulas outside the records, in order of their rows, for a range over them. */
  private outsideOrder: readonly OutsideCell[] | undefined;

  constructor(cells: RecordCells, at: number) {
    this.cells = cells;
    this.places = placesOf(cells);
    this.at = at;
    const { scope } = cells.area;
    this.ends = endsOf(scope, at);
    this.sides = sidesOf(scope, at);
    const rows = new Set<number>();
    const columns = new Map<number, number>();
    for (const c of cells.all()) {
      // A formula that is for its own record has no `$` row there, so such a read is a link too.
      const across = (r: RecordRead) => r.top !== c.row || r.fixed === true;
      if (c.ranges.length === 0 && !c.reads.some(across)) continue;
      const reads = this.counted({ ...c, host: c });
      if ((c.ranges.length === 0 && !reads.some(across)) || this.repeated(c)) continue;
      rows.add(c.row);
      if (c.ranges.length === 0 && !reads.some((r) => across(r) && this.links(r))) continue;
      this.linked.add(c);
      const amount = c.ranges.length > 0 || reads.some((r) => across(r) && this.names(r));
      if (!amount) continue;
      if (c.col < scope.left || c.col > scope.right) columns.set(c.col, 0);
    }
    const starts: RecordCell[] = [];
    for (const c of rows.size > 0 || scope.records === 1 ? cells.all() : []) {
      if (rows.has(c.row) || scope.records === 1) starts.push(c);
      const own = columns.get(c.col);
      if (own !== undefined && !this.linked.has(c) && c.reads.some((r) => r.top === c.row))
        columns.set(c.col, own + 1);
    }
    this.starts = starts;
    this.sums = [...columns]
      .filter(([, own]) => own * 2 <= scope.records)
      .map(([col]) => col)
      .sort((a, b) => a - b);
  }

  /** The first total in the records that leaves out the new record. */
  inRecords(): RecordCell | undefined {
    for (const c of this.starts) {
      this.coverOf(c);
      if (this.found || this.cells.full) break;
    }
    return this.found;
  }

  /**
   * The first total of the edited sheet outside the records that leaves out the new record. Its
   * parts can be outside the records too: `H12=H8+J9` with `H8=F2` and `J9=F3+F4+F5`. For a row
   * below the list, only a total that is lower on the sheet counts.
   */
  outsideRecords(): Host | undefined {
    const { at, cells } = this;
    const { bottom } = cells.area.scope;
    for (const start of cells.outside.values()) {
      if (at > bottom && start.row < at) continue;
      const open: { cell: OutsideCell; parts: readonly OutsideCell[]; k: number }[] = [];
      const enter = (cell: OutsideCell) => {
        this.outside.set(cell, NONE);
        open.push({ cell, parts: this.outsideParts(cell), k: 0 });
      };
      if (!this.outside.has(start)) enter(start);
      for (let last = open.at(-1); last; last = open.at(-1)) {
        if (this.outsideSteps > MAX_OUTSIDE_STEPS || cells.full) return undefined;
        const next = last.parts[last.k];
        last.k += 1;
        if (next && !this.outside.has(next)) enter(next);
        if (next) continue;
        const parts = last.parts.map((c) => this.outside.get(c)!);
        const cover = this.sumOf(last.cell.all, parts, true);
        if (cover === 'total' && (at <= bottom || last.cell.row >= at)) return last.cell;
        this.outside.set(last.cell, cover === 'total' ? NONE : cover);
        open.pop();
      }
    }
    return undefined;
  }

  /** The formulas outside the records that a formula there reads. */
  private outsideParts(cell: OutsideCell): readonly OutsideCell[] {
    const { outside, area } = this.cells;
    const found = new Set<OutsideCell>();
    for (const r of cell.all) {
      if (r.top >= area.scope.top && r.bottom <= area.scope.bottom) continue;
      this.outsideSteps += 1;
      if (r.top === r.bottom && r.left === r.right) {
        const part = outside.get(cellKey(r.top, r.left));
        if (part) found.add(part);
        continue;
      }
      const all = (this.outsideOrder ??= [...outside.values()].sort((a, b) => a.row - b.row));
      let low = 0;
      for (let high = all.length; low < high;) {
        const middle = (low + high) >> 1;
        if (all[middle]!.row < r.top) low = middle + 1;
        else high = middle;
      }
      for (; low < all.length && all[low]!.row <= r.bottom; low += 1) {
        this.outsideSteps += 1;
        if (this.outsideSteps > MAX_OUTSIDE_STEPS) return [];
        if (holds(r, all[low]!.col)) found.add(all[low]!);
      }
    }
    found.delete(cell);
    return [...found];
  }

  /** Whether a formula of another sheet, or a defined name, is such a total. */
  leftOutBy(all: readonly RecordRead[]): boolean {
    if (this.linked.size === 0) return false;
    return this.sumOf(all, [], false) === 'total';
  }

  /**
   * What a formula outside the records takes. `parts` are the covers of the formulas there that it
   * reads. `edited` says that it is on the edited sheet, so `all` has each cell that it reads.
   */
  private sumOf(
    all: readonly RecordRead[],
    parts: readonly Cover[],
    edited: boolean
  ): Cover | 'total' {
    const met = all.filter(this.cells.area.inRows);
    if (met.length === 0 && !parts.some((p) => p.takes || p.spans.length > 0)) return NONE;
    const sum: Sum = {
      reads: met.filter(oneRow),
      ranges: met.filter((r) => !oneRow(r)),
      fixed: met.length > 0 ? this.cells.fixedValues(all, undefined) : new Set(),
    };
    const own = this.readsOf(sum);
    for (const c of own.next) this.coverOf(c);
    const compared = all.some((r) => r.compared);
    return this.join(sum, own, { parts, compared, alone: edited && met.length === all.length });
  }

  /** Whether a read names an amount of the list, or a formula. */
  private names = (r: RecordRead) =>
    this.cells.area.inList(r) || this.cells.formulasAt(r.top, r).length > 0;

  /** Whether a read names an amount, a formula, or the place of an amount. */
  private links = (r: RecordRead) => this.names(r) || this.places.placeOf(r) !== undefined;

  /**
   * The reads of one row without the fixed values. A formula that names only `$` amounts, such as
   * `$F$2*2`, uses no amount with a rate. So it is a link to these amounts, and a total can add it.
   */
  private counted(sum: Sum): readonly RecordRead[] {
    const reads = this.places.countedReads(sum, sum.host);
    const link = sum.fixed.size > 0 && sum.ranges.length === 0 && !reads.some(this.names);
    return link ? sum.reads : reads;
  }

  /** The reads of a formula that name amounts, formulas, or ranges. */
  private named = (c: RecordCell): readonly RecordRead[] => [
    ...this.counted({ ...c, host: c }).filter(this.names),
    ...c.ranges,
  ];

  /** Whether most records repeat a formula that takes more than one record. */
  private repeated(c: RecordCell): boolean {
    const parts = this.named(c);
    return (
      (parts.length > 1 || c.ranges.length > 0) &&
      parts.some((r) => !single(r) || r.top !== c.row || r.fixed) &&
      parts.every((r) => this.cells.repeatsRead(r, c))
    );
  }

  /** Whether a read takes the amount next to the new row at an end of its column. */
  private atEnd(r: RecordRead, ends = this.ends): boolean {
    const row = (col: number) => ends.get(col) ?? -1;
    if (r.left === r.right) return row(r.left) >= r.top && row(r.left) <= r.bottom;
    this.cells.spend(ends.size);
    return [...ends].some(([col, at]) => holds(r, col) && at >= r.top && at <= r.bottom);
  }

  private readsOf(sum: Sum): Reads {
    const { host } = sum;
    const { cells, at } = this;
    const { inList, scope } = cells.area;
    const next = new Set<RecordCell>();
    const spans: Span[] = [];
    const empty: RecordRead[] = [];
    let takes = false;
    let end = false;
    let strict = false;
    let valued = false;
    const columns = new Set<number>();
    const counted = this.counted(sum);
    const reads = [...counted, ...sum.ranges];
    // In `F4*F$2` with two empty cells, `F4` is the amount and `F$2` is the rate.
    const named = this.places.named(reads);
    const own = named.some((r) => !sum.fixed.has(r));
    const places = named.filter(
      (r) =>
        !(r.top < at && r.bottom >= at) &&
        !(own && sum.fixed.has(r)) &&
        !(host && holds(r, host.col))
    );
    for (const r of reads)
      if (r.left === r.right && !inList(r) && cells.takesAmount(r)) columns.add(r.left);
    const add = (r: RecordRead) => {
      if (r.open || (r.top < at && r.bottom >= at)) takes = true;
      else {
        spans.push([Math.max(r.top, scope.top), Math.min(r.bottom, scope.bottom)]);
        strict ||= this.atEnd(r);
        end ||= strict || this.atEnd(r, this.sides);
      }
    };
    for (const r of counted) {
      const formulas = cells.formulasAt(r.top, r);
      for (const c of formulas) if (c !== host) next.add(c);
      // A cell of the list with no formula holds an amount.
      if (inList(r) && formulas.length <= r.right - r.left) {
        add(r);
        valued ||= sum.fixed.has(r);
      } else if (formulas.length === 0) empty.push(r);
    }
    // Without a `$`, an empty neighbor is a part of a window, such as `F3+F4` with no record 3.
    const blank = empty.filter((r) => r.fixed && [...next].some((c) => holds(r, c.col)));
    for (const r of blank) {
      spans.push([r.top, r.top]);
      strict ||= r.top === at - 1 && scope.data.get(r.left)?.below === undefined;
    }
    end ||= strict;
    for (const r of sum.ranges) {
      if (inList(r)) add(r);
      // A new row of a column with a few sums has no cell that a range could take.
      else if (meets(this.sums, r)) {
        for (const c of cells.formulasIn(r)) if (c !== host) next.add(c);
      } else if (cells.takesAmount(r)) add(r);
    }
    const unread = blank.length > 0 || valued;
    return { next: [...next], spans, takes, end, strict, columns, places, amounts: spans, unread };
  }

  /** Whether spans have more than half of the records, on both sides of the new row or up to it. */
  private isMost(spans: readonly Span[], end: boolean): boolean {
    const { at } = this;
    const count = countOf(spans);
    const both = spans.some(([top]) => top < at) && spans.some(([, bottom]) => bottom >= at);
    return count > 1 && count * 2 > this.cells.area.scope.records && (end || both);
  }

  /**
   * What a formula takes with the formulas that it reads, or `total` for a total to refuse. For a
   * formula outside the records, `parts` are the covers of the formulas there that it reads, and
   * `alone` says that it reads no cell there.
   */
  private join(
    sum: Sum,
    own: Reads,
    { parts, compared, alone }: { parts: readonly Cover[]; compared: boolean; alone: boolean } = {
      parts: [],
      compared: false,
      alone: true,
    }
  ): Cover | 'total' {
    const { cells, at } = this;
    const { records, top, bottom } = cells.area.scope;
    const { host } = sum;
    const next = [...own.next.map((c) => this.covers.get(c) ?? NONE), ...parts];
    if (own.takes || next.some((n) => n.takes)) return { ...NONE, takes: true };
    if (records === 1 && alone && this.takesOnly(sum)) return 'total';
    const { places, counted, columns } = this.placed([own, ...next]);
    const all = [...own.spans, ...next.flatMap((n) => n.spans)];
    for (const r of counted) all.push([Math.max(r.top, top), Math.min(r.bottom, bottom)]);
    if (all.length > 8) cells.spend(all.length);
    const spans = joined(all);
    const missing = counted.length > 0 || next.some((n) => n.amounts !== n.spans);
    const amounts = missing ? joined([...own.amounts, ...next.flatMap((n) => n.amounts)]) : spans;
    const strict = own.strict || next.some((n) => n.strict);
    const end =
      own.end || next.some((n) => n.end) || counted.some((r) => this.atEnd(r, this.sides));
    const cover = { spans, takes: false, end, strict, columns, places, amounts };
    if (!this.isMost(spans, end)) return cover;
    // What the formula takes without the amounts that are missing. They never end a refusal.
    const before = this.isMost(amounts, strict)
      ? undefined
      : { ...cover, spans: amounts, end: strict };
    if (host && this.isOwn(host, own)) return before ?? NONE;
    // Two records that a formula outside the records compares, such as `K8-K10` with `K8=F2`.
    const taken = [own.spans, ...next.map((n) => n.spans)].filter((s) => s.length > 0);
    if (compared && taken.length === 2 && taken.every((s) => countOf(s) === 1)) return cover;
    // A row below the list leaves a total in the records at its place, as for a total of the list.
    if (host && at > bottom) {
      if (countOf(spans) < records) return cover;
      if (countOf(amounts) >= records) return before ?? NONE;
      return { ...cover, spans: amounts, end: strict };
    }
    // The other checks know a formula that names each amount itself, but not in its own column.
    const through =
      own.unread ||
      parts.some((p) => p.spans.length > 0) ||
      own.next.some((c) => this.linked.has(c)) ||
      (host && countOf(spans) >= records && own.next.some((c) => c.col === host.col));
    return through ? 'total' : cover;
  }

  /**
   * The cells of `parts` that count as amounts in their total: another part takes an amount of the
   * same column. The other cells wait for a total that reads this one.
   */
  private placed(parts: readonly Cover[]) {
    const columns = new Set<number>();
    const all: RecordRead[] = [];
    for (const p of parts) {
      for (const col of p.columns) columns.add(col);
      for (const r of p.places) all.push(r);
    }
    this.cells.spend(all.length);
    return {
      columns,
      counted: all.filter((r) => columns.has(r.left)),
      places: all.filter((r) => !columns.has(r.left)),
    };
  }

  /**
   * Whether a formula takes the only amount of a list with one record and nothing else of it, as
   * the total `$F$2*2` does. A formula for its own record has no `$` row there, and a typed rate
   * takes no amount.
   */
  private takesOnly({ reads, ranges }: Sum): boolean {
    const { cells } = this;
    const named = ranges.length === 0 ? reads.filter(this.names) : [];
    return (
      named.length > 0 &&
      named.every((r) => r.fixed && !cells.area.inList(r) && cells.takesAmount(r) && this.atEnd(r))
    );
  }

  /** Whether a formula is for its own record: a balance, a comparison, or a form that repeats. */
  private isOwn(host: RecordCell, own: Reads): boolean {
    const { cells, at } = this;
    const taken = own.next.map((c) => ({ c, spans: this.covers.get(c)?.spans ?? [] }));
    const isRow = (spans: readonly Span[], row: number) =>
      countOf(spans) === 1 && spans[0]![0] === row;
    // A balance of two records: the one that starts it, and the amount of the other record.
    const others = taken.filter(({ c }) => c.row !== host.row);
    const amount =
      others.length < taken.length ||
      isRow(own.spans, host.row) ||
      own.places.some((r) => r.top === host.row && single(r));
    if (amount && others.length === 1) {
      const { c, spans } = others[0]!;
      if (c.col === host.col && isRow(spans, c.row) && cells.isNext(c, host.row)) return true;
    }
    // A comparison of two neighbor records, one of which can come from a copy in the same row.
    if (host.reads.some((r) => r.compared)) {
      const rows = [own.spans, ...taken.map((t) => t.spans)].filter((spans) => spans.length > 0);
      if (rows.length === 2 && rows.every((spans) => countOf(spans) === 1)) {
        const [x, y] = [rows[0]![0]![0], rows[1]![0]![0]];
        if ((x === host.row || y === host.row) && Math.abs(x - y) === 1) return true;
      }
    }
    if (this.named(host).every((r) => cells.repeatsRead(r, host))) return true;
    const parts = partsOf(cells, host);
    return parts.some((run) => {
      if (!single(run) || (run.top !== at && run.top !== at - 1) || holds(run, host.col))
        return false;
      const same = parts.filter((r) => sameColumns(r, run));
      cells.spend(parts.length);
      return comparesRecord(host, same, run) || repeats(cells, host, same, run);
    });
  }

  /** Read the formulas that `start` reaches, each one once and after the ones that it reads. */
  private coverOf(start: RecordCell): void {
    if (this.covers.has(start)) return;
    const { covers, cells } = this;
    const open: { cell: RecordCell; own: Reads; k: number }[] = [];
    const enter = (cell: RecordCell) => {
      // A formula that reads itself through others has no result, so it counts as no amount.
      covers.set(cell, NONE);
      if (!this.repeated(cell))
        open.push({ cell, own: this.readsOf({ ...cell, host: cell }), k: 0 });
    };
    enter(start);
    for (let last = open.at(-1); last && !cells.full; last = open.at(-1)) {
      const next = last.own.next[last.k];
      last.k += 1;
      if (next && !covers.has(next)) enter(next);
      if (next) continue;
      const cover = this.join({ ...last.cell, host: last.cell }, last.own);
      covers.set(last.cell, cover === 'total' ? NONE : cover);
      if (cover === 'total') this.found ??= last.cell;
      open.pop();
    }
  }
}
