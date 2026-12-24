// The amounts of other records that go with a deleted record of the sheet filter (`structure.ts`).
//
// A record can hold an amount that belongs to other records too: the total of a group of payments,
// `D3=SUM(C2:C3)`, or a payment in two parts, `E2=C2+C3`. A range that takes this cell, such as
// `SUM(Bank!D2:D5)`, shrinks with the deleted row and gives no error value, so the total would lose
// the payment in row 2 with no sign. ECMA-376 gives no rule for a deleted row, so the store refuses
// it. A reference to the cell alone gives an error value, or refuses the delete by `losesRecord`.
//
// The amount stays, and the delete is allowed, in each of these cases:
//
// - Another record holds a formula in the same column that surely adds it, in the rows of the range,
//   as the next running balance does (`D3=SUM(C$1:C3)`, `D3=D2+C3`). A formula that only names the
//   amount is no proof: `SUMIF(A$2:A$5,A5,C$2:C$5)` in D5 adds the payments of another day, and
//   `C5/SUM(C$2:C$5)` divides by them (`amount-uses.ts`).
// - The records repeat the formula, and a copy takes the amount: `MAX(C$2:C3)`, or a window such as
//   the average of the last three rows. When the formula selects amounts by the key of its record, as
//   `SUMIF(A$2:A$5,A3,C$2:C$5)` does, the record of each such amount must hold a copy itself.
//   A copy that subtracts an amount again, as `SUM(C$2:C$9)-SUM(C$3:C$9)` does, does not hold it.
// - The range takes the amount itself, as `SUM(Bank!C2:D5)` and a lookup in the whole list do.
// - Only text or no value is there, or the formula uses it as a fixed value (`fixedValues`), a
//   divisor, or a value to compare or to rank.
// - The key of its record is a different typed value, so a conditional sum does not take it.
//
// The store refuses each other form. It does not evaluate a formula to find out more.
//
// The formulas are the `x:f` of the cells that exist (`CT_CellFormula`, 18.3.1.40), and the values
// their `x:v` with the type `x:c/@t` (`ST_CellType`, 18.18.11). The functions are the ones of
// 18.17.7, such as `SUMIF` (18.17.7.307). The search starts with the first range
// that takes a cell of the deleted row. It reads the records next to that row, one after another, and
// stops when each amount has another formula. So a running balance costs two records. Each read is a
// step, and a search past the limit refuses the delete.

import type { Element } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { MAX_ROWS, formatCellRef } from '../cell-ref.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import { recordAfter, recordBefore, type RowRecord } from '../workbook/row-trie.ts';
import {
  cellKey,
  cellRowsBetween,
  indexTree,
  rowRecordOf,
  type CellEntry,
  type SheetIndex,
} from '../workbook/sheet-index.ts';
import { strictest, type CopyRule, type FormulaUses } from './amount-uses.ts';
import type { Host, RecordRead, RecordScope } from './record-cells.ts';

/** The most steps of the search for one edit. */
const MAX_STEPS = 1_000_000;
/** The most separate parts that the amounts of one cell can have in the search. */
const MAX_PARTS = 64;

type Box = Pick<RecordRead, 'top' | 'bottom' | 'left' | 'right'>;

/** One reference to amounts of other records, also through the other cells of the own record. */
interface Take {
  readonly read: RecordRead;
  /** The column of the formula that names it, and its place there. A copy has the same one. */
  readonly id: string;
  /** `AmountUse.sign`, `sure` and `keys`, through each formula up to the cell. */
  readonly sign?: 1 | -1;
  readonly sure: boolean;
  readonly keys: readonly number[];
}

/** What a cell takes with the formulas of its record that it reads. */
interface Taken {
  /** The references to other records. */
  readonly takes: readonly Take[];
  /** The references to the own record alone. */
  readonly own: readonly Take[];
  readonly rule: CopyRule;
  /** Each formula with amounts, by its column. */
  readonly formulas: ReadonlyMap<number, FormulaUses>;
}

/** Amounts of other records, and the nearest records whose formula holds them too. */
interface Part extends Box {
  /** What takes these amounts in the deleted record. */
  readonly take: Take;
  readonly above?: number;
  readonly below?: number;
}

/** The deleted record, and how to read its sheet. */
export interface DeletedRecord {
  readonly index: SheetIndex;
  readonly scope: RecordScope;
  /** The deleted row, 0-based. */
  readonly at: number;
  /** The name of the sheet, for a refusal. */
  readonly sheet: string;
  /** What each formula text of a cell does with its own sheet. A wrapper holds more than one. */
  readonly usesOf: (cell: CellEntry) => readonly FormulaUses[];
  /** The ones that a formula of the record uses as a fixed value. */
  readonly fixedOf: (reads: readonly RecordRead[], host: Host) => ReadonlySet<RecordRead>;
  /** Whether a record surely has another value than the deleted one in a column. */
  readonly differs: (row: number, col: number) => boolean;
}

/** The part of `box` in `by`, and the parts outside it. */
function cut<T extends Box>(box: T, by: Box): { readonly inside?: T; readonly outside: T[] } {
  const top = Math.max(box.top, by.top);
  const bottom = Math.min(box.bottom, by.bottom);
  const left = Math.max(box.left, by.left);
  const right = Math.min(box.right, by.right);
  if (top > bottom || left > right) return { outside: [box] };
  const outside: T[] = [];
  if (box.top < top) outside.push({ ...box, bottom: top - 1 });
  if (box.bottom > bottom) outside.push({ ...box, top: bottom + 1 });
  if (box.left < left) outside.push({ ...box, top, bottom, right: left - 1 });
  if (box.right > right) outside.push({ ...box, top, bottom, left: right + 1 });
  return { inside: { ...box, top, bottom, left, right }, outside };
}

/**
 * Whether the records repeat the range `own` for a row that is `by` rows away, and the two ranges
 * share a row. The totals of two groups share none.
 */
const isWindow = (own: RecordRead, other: RecordRead, by: number): boolean =>
  own.relative === true &&
  other.relative === true &&
  other.left === own.left &&
  other.right === own.right &&
  other.top - own.top === by &&
  other.bottom - own.bottom === by &&
  Math.abs(by) <= own.bottom - own.top;

const hasFormula = (el: Element) =>
  child(el, 'x:f') !== undefined || wrappedFormulas(el).length > 0;

/** Whether a cell can hold an amount. A formula with no stored type can. */
function isAmount(el: Element): boolean {
  const type = attr(el, 't') ?? 'n';
  if (type === 'n') return hasFormula(el) || child(el, 'x:v') !== undefined;
  return type === 'e' && hasFormula(el);
}

/** Whether a cell holds a typed value, or a formula that gives a number. */
const isFilled = (el: Element) =>
  hasFormula(el)
    ? (attr(el, 't') ?? 'n') === 'n'
    : attr(el, 't') === 'inlineStr' || textOf(child(el, 'x:v')) !== '';

const meetsBox = (a: Box, b: Box) =>
  a.top <= b.bottom && a.bottom >= b.top && a.left <= b.right && a.right >= b.left;

/** Whether a record repeats each formula of `own`. */
const isCopy = (own: Taken, other: Taken): boolean =>
  own.rule === other.rule &&
  [...own.formulas].every(([col, { shape, ranges }]) => {
    const copy = other.formulas.get(col);
    return copy !== undefined && (copy.shape === shape || copy.ranges === ranges);
  });

/** Whether a record repeats each formula of `own` with the same ranges, so it holds the same sum. */
const isExact = (own: Taken, other: Taken): boolean =>
  [...own.formulas].every(([col, { ranges }]) => other.formulas.get(col)?.ranges === ranges);

/** The parts of the boxes that are not in `by`. */
const without = <T extends Box>(boxes: readonly T[], by: Box): T[] =>
  boxes.flatMap((box) => cut(box, by).outside);

/**
 * The parts of `box` that a formula with the use `take` still holds after its other uses. A copy by
 * shape, such as `SUM(C$2:C$9)-SUM(C$3:C$9)`, can add a range and subtract most of it again. An
 * amount of the own record that the formula adds back, as a balance does, stays.
 */
function heldBy({ takes, own }: Taken, take: Take, box: Box): readonly Box[] {
  const adds = (t: Take) => take.sign !== undefined && t.sign === take.sign;
  const back = own.filter((t) => t.sure && adds(t));
  let held: readonly Box[] = [box];
  for (const other of [...takes, ...own]) {
    if (other.id === take.id || adds(other)) continue;
    const { top, bottom, left, right } = other.read;
    let off: readonly Box[] = [{ top, bottom, left, right }];
    for (const { read } of back) off = without(off, read);
    for (const part of off) held = without(held, part);
  }
  return held;
}

/** The cells of a row in the columns of a box. */
function* cellsIn({ cols, byCol }: RowRecord, { left, right }: Box): Iterable<CellEntry> {
  let low = 0;
  for (let high = cols.length; low < high;) {
    const middle = (low + high) >> 1;
    if (cols[middle]! < left) low = middle + 1;
    else high = middle;
  }
  for (; low < cols.length && cols[low]! <= right; low += 1) yield byCol[low]!;
}

/** The cells of one deleted record that take amounts of other records. */
export class DeletedTotals {
  private readonly own: DeletedRecord;
  private readonly record: RowRecord | undefined;
  private readonly parts = new Map<number, readonly Part[]>();
  /** What each cell of the deleted record takes, by its column. */
  private readonly deleted = new Map<number, Taken>();
  private readonly known = new Map<number, Taken>();
  private readonly answers = new Map<string, string | undefined>();
  private steps = 0;

  constructor(own: DeletedRecord) {
    this.own = own;
    this.record = rowRecordOf(own.index, own.at);
  }

  private get full(): boolean {
    return this.steps > MAX_STEPS;
  }

  /**
   * The cell of the deleted row, such as `Bank!D3`, whose amounts of other records the range `r`
   * would lose, or undefined. A range of the deleted row alone gives an error value.
   */
  lostBy = (r: RecordRead): string | undefined => {
    const { at } = this.own;
    // The other end of an open range is not known.
    const range: Box = r.open ? { ...r, top: 0, bottom: MAX_ROWS - 1 } : r;
    if (range.top > at || range.bottom < at || range.top === range.bottom) return undefined;
    const key = `${range.top}:${range.bottom}:${range.left}:${range.right}:${r.open ?? ''}`;
    if (!this.answers.has(key)) this.answers.set(key, this.find(range, r.open !== undefined));
    return this.answers.get(key);
  };

  private find(range: Box, open: boolean): string | undefined {
    if (!this.record) return undefined;
    for (const cell of cellsIn(this.record, range)) {
      this.steps += 1;
      if (this.partsOf(cell).some((part) => this.loses(part, range, open, cell.col)))
        return `${this.own.sheet}!${formatCellRef(cell)}`;
    }
    return undefined;
  }

  /** Whether the range loses the amounts of a part when the row goes. `col` holds their total. */
  private loses(part: Part, range: Box, open: boolean, col: number): boolean {
    this.steps += 1;
    const { above, below } = part;
    if (above !== undefined && above >= range.top) return false;
    if (below !== undefined && below <= range.bottom) return false;
    const rest = open ? [part] : cut(part, range).outside;
    return rest.some((box) => this.losesAmount(box, part.take, range, col));
  }

  /** Whether an amount of `box` is in no other cell of the column `col` that the range takes. */
  private losesAmount(box: Box, take: Take, range: Box, col: number): boolean {
    for (const record of cellRowsBetween(this.own.index, box.top, box.bottom) ?? []) {
      this.steps += 1;
      let copied: boolean | undefined;
      for (const { el, ...at } of cellsIn(record, box)) {
        this.steps += 1;
        if (!isAmount(el)) continue;
        if (take.keys.some((key) => this.own.differs(at.row, key))) break;
        const inRange = at.row >= range.top && at.row <= range.bottom;
        copied ??= inRange && this.takesOwn(record, take, col);
        if (!copied) return true;
      }
      if (this.full) return true;
    }
    return false;
  }

  /**
   * Whether a record holds a copy of a total by key in the column `col`, so that the copy takes the
   * amount of this record. An amount with the key of the deleted record is then in both.
   */
  private takesOwn(record: RowRecord, take: Take, col: number): boolean {
    const own = this.deleted.get(col);
    if (own?.rule !== 'own') return false;
    const { row } = record;
    for (const cell of cellsIn(record, { top: row, bottom: row, left: col, right: col })) {
      const other = this.takes(cell);
      this.steps += other.takes.length + other.own.length;
      const same = [...other.takes, ...other.own].find((t) => t.id === take.id);
      if (!same || !isAmount(cell.el) || !isCopy(own, other)) return false;
      return same.read.top <= row && same.read.bottom >= row;
    }
    return false;
  }

  /** The amounts of other records that a cell of the deleted row takes. */
  private partsOf(cell: CellEntry): readonly Part[] {
    let parts = this.parts.get(cell.col);
    if (!parts) this.parts.set(cell.col, (parts = this.findParts(cell)));
    return parts;
  }

  private findParts(cell: CellEntry): readonly Part[] {
    // A formula with a text or a logical result, such as a label, is no amount.
    if (!hasFormula(cell.el) || !isAmount(cell.el)) return [];
    const { at, scope } = this.own;
    const parts = new Map<string, Part>();
    const taken = this.takes(cell, true);
    this.deleted.set(cell.col, taken);
    for (const take of taken.takes)
      for (const [top, bottom] of [
        [Math.max(take.read.top, scope.top), Math.min(take.read.bottom, at - 1)],
        [Math.max(take.read.top, at + 1), Math.min(take.read.bottom, scope.bottom)],
      ] as const)
        if (top <= bottom) {
          const { left, right } = take.read;
          const key = `${top}:${bottom}:${left}:${right}`;
          const old = parts.get(key)?.take;
          // `SUM(C$1:C4)-SUM(C$1:C3)` adds and subtracts the same amounts, so it holds none of them.
          if (old?.sure && take.sure && old.sign !== take.sign) {
            parts.delete(key);
            continue;
          }
          // With two uses of the same amounts, only a copy of the formula surely holds both.
          const { id, read } = old ?? take;
          const own: Take = old ? { id, read, sure: false, keys: [] } : take;
          parts.set(key, { top, bottom, left, right, take: own });
        }
    return this.walk(this.walk([...parts.values()], cell.col, 'above'), cell.col, 'below');
  }

  /**
   * `parts` with the nearest record on one side of the deleted row whose formula in the column `col`
   * surely holds them. A part that a formula holds only partly is cut.
   */
  private walk(parts: readonly Part[], col: number, side: 'above' | 'below'): readonly Part[] {
    const { at, index, scope } = this.own;
    const own = this.deleted.get(col)!;
    const tree = indexTree(index)?.tree;
    const next = side === 'above' ? recordBefore : recordAfter;
    const done: Part[] = [];
    let rest = parts;
    let record = rest.length > 0 ? next(tree, at) : undefined;
    while (record && rest.length > 0 && record.row >= scope.top && record.row <= scope.bottom) {
      const { row } = record;
      this.steps += 1;
      for (const cell of cellsIn(record, { top: row, bottom: row, left: col, right: col })) {
        if (!isAmount(cell.el)) continue;
        const other = this.takes(cell);
        const reads = other.takes;
        this.steps += reads.length * rest.length;
        if (this.full || rest.length + done.length > MAX_PARTS) {
          this.steps = MAX_STEPS + 1;
          return [...done, ...rest];
        }
        const copy = (own.rule === 'all' || own.rule === 'same') && isCopy(own, other);
        const exact = copy && isExact(own, other);
        rest = rest.flatMap((part) => {
          const { take } = part;
          const adds = (t: Take) => t.sure && take.sign !== undefined && t.sign === take.sign;
          const repeats = (t: Take) => copy && t.id === take.id;
          const windowed = (t: Take) => repeats(t) || (take.sure && adds(t));
          const window = reads.find((t) => windowed(t) && isWindow(take.read, t.read, row - at));
          if (window && heldBy(other, window, window.read)[0] === window.read) {
            done.push({ ...part, [side]: row });
            return [];
          }
          let left = [part];
          for (const t of reads)
            if (repeats(t) || adds(t))
              left = left.flatMap((p) => {
                const { inside, outside } = cut(p, t.read);
                if (!inside) return outside;
                if (!repeats(t) && this.takesTwice(other, t, inside)) return [p];
                this.steps += other.takes.length + other.own.length;
                const held = exact ? [inside] : heldBy(other, t, inside);
                let lost: Part[] = [inside];
                for (const box of held) {
                  done.push({ ...inside, ...box, [side]: row });
                  lost = without(lost, box);
                }
                return [...outside, ...lost];
              });
          return left;
        });
      }
      record = next(tree, row);
    }
    return [...done, ...rest];
  }

  /** Whether a formula names the amounts of `box` once more, such as to subtract them again. */
  private takesTwice(taken: Taken, take: Take, box: Box): boolean {
    const all = [...taken.takes, ...taken.own];
    this.steps += all.length;
    return this.full || all.some((t) => t !== take && meetsBox(t.read, box));
  }

  /**
   * What a cell takes from other rows, also through the other cells of its own row: `F3=E3*2` with
   * `E3=C2+C3`. With `counted`, a fixed value does not count, unless the formula has nothing else.
   */
  private takes(start: CellEntry, counted = false): Taken {
    const key = cellKey(start.row, start.col);
    const known = counted ? undefined : this.known.get(key);
    if (known) return known;
    const record = rowRecordOf(this.own.index, start.row);
    const takes: Take[] = [];
    const own: Take[] = [];
    const formulas = new Map<number, FormulaUses>();
    let rule: CopyRule = 'all';
    /** A cell of the own record counts more than once, so no amount is there in full. */
    let repeated = false;
    const seen = new Set([start.col]);
    const queue: { readonly cell: CellEntry; readonly by: Omit<Take, 'read' | 'id'> }[] = [
      { cell: start, by: { sign: 1, sure: true, keys: [] } },
    ];
    for (const { cell, by } of queue) {
      if (this.full) break;
      const texts = this.own.usesOf(cell);
      const all = texts.flatMap((t) => t.uses);
      this.steps += all.length + 1;
      const amounts = all.filter((u) => u.amount);
      if (amounts.length === 0) continue;
      // The copies of a wrapped formula, and a formula that gives a text here, prove nothing.
      const [text] = texts;
      const filled = (col: number) => {
        const at = { top: cell.row, bottom: cell.row, left: col, right: col };
        return record !== undefined && [...cellsIn(record, at)].some(({ el }) => isFilled(el));
      };
      const clear = texts.length === 1 && text!.needs.every(filled);
      rule = strictest(rule, clear ? text!.rule : 'unclear');
      formulas.set(cell.col, text!);
      const fixed = counted
        ? this.own.fixedOf(
            all.map((u) => u.read),
            cell
          )
        : undefined;
      const rest = fixed?.size ? amounts.filter((u) => !fixed.has(u.read)) : amounts;
      for (const use of rest.length > 0 ? rest : amounts) {
        const { read: r } = use;
        const signed = by.sign !== undefined && use.sign !== undefined;
        const to = {
          ...(signed && { sign: by.sign === use.sign ? (1 as const) : (-1 as const) }),
          sure: by.sure && use.sure && clear,
          keys: [...by.keys, ...(use.keys ?? [])],
        };
        const take: Take = { ...to, read: r, id: `${cell.col}:${all.indexOf(use)}` };
        (r.top < start.row || r.bottom > start.row ? takes : own).push(take);
        if (r.top > start.row || r.bottom < start.row || !record) continue;
        for (const next of cellsIn(record, r)) {
          this.steps += 1;
          if (seen.has(next.col)) repeated ||= hasFormula(next.el);
          else if (hasFormula(next.el)) queue.push({ cell: next, by: to });
          seen.add(next.col);
        }
      }
    }
    const once = (list: readonly Take[]) =>
      repeated ? list.map((t) => ({ ...t, sure: false })) : list;
    const taken: Taken = { takes: once(takes), own: once(own), rule, formulas };
    if (!counted) this.known.set(key, taken);
    return taken;
  }
}
