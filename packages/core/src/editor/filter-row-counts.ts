// How often a total counts the amount of a new row of a filtered list (`filter-row-progress.ts`).
//
// A report can add the totals of a list and not its amounts: `Report!B2=SUM(Bank!D2:D5)`, where D3
// and D5 hold the total of each day (`SUM`, ECMA-376 Part 1, 18.17.7.306). A range over the new row
// then does not count its amount. The amount is in the result only when a total in column D takes it.
// With no such total, the report shows no error and misses the payment. With two, it has it twice.
//
// So this module follows the formulas (`x:f`, `CT_CellFormula`, 18.3.1.40) from a total down to the
// new row, and gives the number of times that the result adds the amount:
//
// - A reference counts when the formula adds its cells in full (`amountUses`).
// - A conditional sum such as `SUMIF(A:A,A3,C:C)` (18.17.7.307) or `SUMIFS` (18.17.7.308) counts it
//   when the row has the typed key of the formula, such as its day (`keysMatch`).
// - A cell with a formula counts what that formula counts.
//
// The answer is undefined when the text or the keys leave a doubt: another condition, a factor, a
// name, `INDIRECT`, or a key that is a formula. The caller then promises nothing. No stored result is
// read, because an edit can have made it old, and no formula is evaluated.
//
// The column of the totals has one of these kinds (`totalColumn`):
//
// - `typed`: no formula. The new row needs an amount there.
// - `record`: each formula reads its own record, such as `C3*0.2`. The new row needs one too.
// - `running`: a formula continues the one of another record, such as a balance.
// - `group`: a formula adds other records, such as the total of a day. The new row can be in one of
//   them, or it needs its own total.
//
// Work: the rows of a column once for each revision of its sheet, and the text of each formula once
// for each place. One answer reads at most `MAX_STEPS` rows and references, and a longer search gives
// undefined. Nothing loops over the rows that a reference names.

import {
  attr,
  cellKey,
  child,
  children,
  formatCellRef,
  sharedFormulaText,
  sheetByName,
  sheetIndex,
  sheetNameKey,
  textOf,
  workbookIndex,
  xmlPartOf,
  type CellEntry,
  type Element,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { MAX_ROWS } from '../store/cell-ref.ts';
import { tokenizeFormula } from '../store/formula/tokenizer.ts';
import { amountUses, type AmountUse, type FormulaUses } from '../store/structure/amount-uses.ts';
import { referenceWithRows } from '../store/structure/references.ts';
import { keysMatch, plainKey } from '../store/structure/typed-keys.ts';
import { wrappedFormulas } from '../store/workbook/cell-formula.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import type { EditRefusal } from './cell-input.ts';
import type { TargetBlocker } from './filter-row-target.ts';
import { BUILDS } from './filter-row-totals.ts';
import { partSum, sumFromHeader } from './insert-sums.ts';

/** The most rows and references that one answer reads. */
const MAX_STEPS = 1_000_000;
/** The most formulas between a total and an amount. */
const MAX_DEPTH = 32;
/** The most columns of one reference that the search follows. */
const MAX_WIDTH = 64;

/** The list with the new row. */
export interface CountedList {
  readonly pkg: XlsxPackage;
  readonly part: XmlPart;
  readonly name: string;
  readonly range: TableRange;
}

/** A formula text, without the `=`, and its cell. */
export interface PlacedText {
  readonly text: string;
  /** The name of its sheet. */
  readonly host: string;
  readonly row: number;
  readonly col: number;
}

/** How often a result adds the amount of the new row in each column. A subtracted one is negative. */
type Times = ReadonlyMap<number, number>;
const NONE: Times = new Map();

/** What a text does with the cells of each sheet that it names. */
interface Parsed {
  /** A name, or a function that builds a reference, can take any cell. */
  readonly hides: boolean;
  /** The text only names it, and builds no reference. */
  readonly named: boolean;
  readonly sheets: readonly { readonly key: string; readonly uses: FormulaUses }[];
}

const NO_EDIT = { axis: 'rows', kind: 'insert', at: 0, count: 1 } as const;
const NO_ORDER: ReadonlyMap<string, number> = new Map();

function parse({ text, host, row, col }: PlacedText): Parsed {
  const read = tokenizeFormula(text);
  if (!read.ok) return { hides: true, named: false, sheets: [] };
  const own = sheetNameKey(host);
  const keys = new Set<string>();
  let hides = false;
  let builds = false;
  for (const token of read.tokens) {
    if (token.kind === 'name') hides = true;
    else if (token.kind === 'structured') builds = true;
    else if (token.kind === 'function') builds ||= BUILDS.has(token.text.toUpperCase());
    if (token.kind !== 'reference') continue;
    const { sheet } = token;
    if (!sheet) keys.add(own);
    else if (sheet.book !== undefined) builds ||= sheet.book === '0';
    else if (sheet.sheets.length === 1) keys.add(sheetNameKey(sheet.sheets[0]!));
    else builds = true;
  }
  const sheets = [...keys].map((key) => ({
    key,
    uses: amountUses(text, { edit: NO_EDIT, sheet: key, host: own, order: NO_ORDER }, { row, col }),
  }));
  return { hides: hides || builds, named: hides && !builds, sheets };
}

/** The last reading of the formula of each cell. A cell that moves gets another element. */
const parsedCells = new WeakMap<Element, { readonly at: PlacedText; readonly parsed: Parsed }>();

function parseCell(el: Element, at: PlacedText): Parsed {
  const known = parsedCells.get(el);
  const same =
    known?.at.text === at.text &&
    known.at.host === at.host &&
    known.at.row === at.row &&
    known.at.col === at.col;
  if (same) return known.parsed;
  const parsed = parse(at);
  parsedCells.set(el, { at, parsed });
  return parsed;
}

/** The cells with a formula in each column that was read, in row order, for each sheet revision. */
const columns = new WeakMap<XmlPart, Map<number, readonly CellEntry[]>>();

const hasFormula = (el: Element) =>
  child(el, 'x:f') !== undefined || wrappedFormulas(el).length > 0;

function formulasIn(part: XmlPart, col: number, spend: (steps: number) => void) {
  let known = columns.get(part);
  if (!known) columns.set(part, (known = new Map()));
  let cells = known.get(col);
  if (!cells) {
    const found: CellEntry[] = [];
    let rows = 0;
    for (const { byCol } of rowsBetween(sheetIndex(part), 0, MAX_ROWS - 1) ?? []) {
      rows += 1;
      const cell = byCol.find((c) => c.col >= col);
      if (cell?.col === col && hasFormula(cell.el)) found.push(cell);
    }
    spend(rows);
    known.set(col, (cells = found));
  }
  return cells;
}

/** Each cell with a formula of a sheet revision. */
const allFormulas = new WeakMap<XmlPart, readonly CellEntry[]>();

function formulasOf(part: XmlPart): readonly CellEntry[] {
  let known = allFormulas.get(part);
  if (!known) {
    known = [...sheetIndex(part).cells.values()].filter(({ el }) => hasFormula(el));
    allFormulas.set(part, known);
  }
  return known;
}

/** The cell of a sheet, or undefined when it holds nothing. */
const cellIn = (part: XmlPart, row: number, col: number): CellEntry | undefined =>
  sheetIndex(part).cells.get(cellKey(row, col));

/** Whether a cell holds a value or a formula. */
export const isFilled = (part: XmlPart, row: number, col: number): boolean => {
  const el = cellIn(part, row, col)?.el;
  return el !== undefined && (hasFormula(el) || el.children.some((n) => n.type === 'element'));
};

/** Whether a cell holds a typed number other than 0. */
function holdsNumber(part: XmlPart, row: number, col: number): boolean {
  const el = cellIn(part, row, col)?.el;
  const type = el?.attrs.find((a) => a.ns === '' && a.local === 't')?.value ?? 'n';
  return !!el && !hasFormula(el) && type === 'n' && Number(textOf(child(el, 'x:v')) || 0) !== 0;
}

/** Whether a formula surely adds the amounts of a reference, or the ones with the key of its record. */
const isExact = (use: AmountUse, { rule }: FormulaUses): boolean =>
  use.sign !== undefined && !use.read.open && (use.sure || (!!use.byKeys && rule === 'own'));

/** The search for one new row and the columns that can hold its amount. */
class RowCounter {
  private readonly list: CountedList;
  private readonly key: string;
  private readonly row: number;
  private readonly amounts: Pick<ReadonlySet<number>, 'has'>;
  private readonly known = new Map<string, Times | undefined>();
  private steps = 0;
  private depth = 0;

  constructor(list: CountedList, row: number, amounts: Pick<ReadonlySet<number>, 'has'>) {
    this.list = list;
    this.key = sheetNameKey(list.name);
    this.row = row;
    this.amounts = amounts;
  }

  private readonly spend = (steps: number): void => {
    this.steps += steps;
  };

  private partOf(key: string): XmlPart | undefined {
    const { pkg, part } = this.list;
    if (key === this.key) return part;
    const index = workbookIndex(pkg);
    return index && xmlPartOf(pkg, sheetByName(index, key)?.partName);
  }

  /** What the formula `at` adds. */
  text(at: PlacedText): Times | undefined {
    return this.parsed(parse(at), at);
  }

  /** What the cell of the list in `row` and `col` adds. */
  cell(row: number, col: number): Times | undefined {
    const entry = cellIn(this.list.part, row, col);
    return entry && hasFormula(entry.el) ? this.formula(this.key, this.list.part, entry) : NONE;
  }

  private formula(key: string, part: XmlPart, cell: CellEntry): Times | undefined {
    const { row, col, el } = cell;
    const id = `${key}:${row}:${col}`;
    if (this.known.has(id)) return this.known.get(id);
    // A loop reaches this answer again.
    this.known.set(id, undefined);
    const text = sharedFormulaText(part, cell);
    if (text === undefined || this.depth >= MAX_DEPTH) return undefined;
    const at = { text, host: key, row, col };
    this.depth += 1;
    const times = this.parsed(parseCell(el, at), at);
    this.depth -= 1;
    this.known.set(id, times);
    return times;
  }

  private parsed({ hides, sheets }: Parsed, { host, row }: PlacedText): Times | undefined {
    if (hides) return undefined;
    const total = new Map<number, number>();
    for (const { key, uses } of sheets) {
      const part = this.partOf(key);
      if (!part) return undefined;
      for (const use of uses.uses) {
        if (!use.amount) continue;
        const parts = this.inBox(key, part, use);
        if (!parts) return undefined;
        for (const { row: own, times } of parts) {
          if (!times) return undefined;
          if (times.size === 0) continue;
          if (!isExact(use, uses)) return undefined;
          if (use.byKeys && !use.sure) {
            const same = this.sameKeys(part, row, own, use.keys ?? []);
            if (same === undefined) return undefined;
            if (!same) continue;
          }
          for (const [col, n] of times) total.set(col, (total.get(col) ?? 0) + n * use.sign!);
        }
      }
      // `IF(C3="","",SUM(C2:C3))` gives a text while C3 is empty.
      const hostPart = this.partOf(sheetNameKey(host));
      if (uses.needs.some((col) => !hostPart || !isFilled(hostPart, row, col))) return NONE;
    }
    for (const [col, n] of total) if (n === 0) total.delete(col);
    return total;
  }

  /** The cells of a reference that can hold the amount, with what each one adds. */
  private inBox(key: string, part: XmlPart, { read }: AmountUse) {
    const { top, bottom, left, right } = read;
    if (right - left >= MAX_WIDTH) return undefined;
    const isOwn = key === this.key && top <= this.row && bottom >= this.row;
    const found: { readonly row: number; readonly times: Times | undefined }[] = [];
    for (let col = left; col <= right; col += 1) {
      const isAmount = isOwn && this.amounts.has(col);
      if (isAmount) found.push({ row: this.row, times: new Map([[col, 1]]) });
      for (const entry of formulasIn(part, col, this.spend)) {
        if (entry.row > bottom) break;
        if (entry.row < top || (isAmount && entry.row === this.row)) continue;
        this.spend(1);
        if (this.steps > MAX_STEPS) return undefined;
        found.push({ row: entry.row, times: this.formula(key, part, entry) });
      }
    }
    return found;
  }

  /** Whether the row `row` has the keys of the row `own` of the formula. */
  private sameKeys(part: XmlPart, own: number, row: number, cols: readonly number[]) {
    let same: boolean | undefined = true;
    for (const col of cols) {
      const [a, b] = [own, row].map((r) => {
        const cell = cellIn(part, r, col);
        return cell && plainKey(this.list.pkg, cell);
      });
      const equal = a === undefined || b === undefined ? undefined : keysMatch(a, b);
      if (equal === false) return false;
      if (equal === undefined) same = undefined;
    }
    return same;
  }
}

/** What the formulas in one column of the records are. */
export interface TotalColumn {
  readonly kind: 'typed' | 'record' | 'running' | 'group';
  /** For `group`: the columns of the amounts, each with its sign in the totals. */
  readonly amounts: ReadonlyMap<number, 1 | -1>;
  /** For `group`: the columns that must have the key of a total. */
  readonly keys: ReadonlySet<number>;
  /** For `group`: each total takes the records with its key, and no other form is there. */
  readonly byKeys: boolean;
  /** For `group`: the first cell whose formula leaves a doubt about the rows that it takes. */
  readonly unclear?: string;
  /** The key cells that are empty in the row of `unclear`, when they are the doubt. */
  readonly blank?: { readonly row: number; readonly cols: readonly number[] };
  /** The number of the formulas. A count of one row reads each of them. */
  readonly size: number;
}

const oneRow = ({ read }: AmountUse, row: number) => read.top === row && read.bottom === row;

/** The names that hold one cell or a value, for each revision of the defined names. */
const plainNames = new WeakMap<Element, ReadonlySet<string>>();

/** Whether a name in a text can hold a range (`x:definedName`, ECMA-376 Part 1, 18.2.5). */
function namesRange(pkg: XlsxPackage, text: string): boolean {
  const root = xmlPartOf(pkg, workbookIndex(pkg)?.mainPart)?.root;
  const el = child(root, 'x:definedNames');
  const read = tokenizeFormula(text);
  if (!read.ok || !el) return true;
  let plain = plainNames.get(el);
  if (!plain) {
    const found = new Map<string, boolean>();
    for (const own of children(el, 'x:definedName')) {
      const value = tokenizeFormula(textOf(own));
      const one =
        value.ok &&
        value.tokens.every((t) =>
          t.kind === 'reference' ? !t.to : t.kind !== 'name' && t.kind !== 'function'
        );
      // Two sheets can each have the same name.
      const key = sheetNameKey(attr(own, 'name') ?? '');
      found.set(key, one && found.get(key) !== false);
    }
    plain = new Set([...found].flatMap(([key, one]) => (one ? [key] : [])));
    plainNames.set(el, plain);
  }
  return read.tokens.some((t) => t.kind === 'name' && !plain.has(sheetNameKey(t.text)));
}

/** What a formula in the column `col` of the records takes, with its uses of other records. */
function recordFormula(list: CountedList, cell: CellEntry) {
  const { row, col, el } = cell;
  const text = sharedFormulaText(list.part, cell);
  if (text === undefined) return { kind: 'group', others: [] } as const;
  const at = { text, host: list.name, row, col };
  return recordText(list, at, parseCell(el, at));
}

function recordText(
  { pkg, name }: CountedList,
  { text, row, col }: PlacedText,
  { hides, named, sheets }: Parsed
) {
  const uses = sheets.find(({ key }) => key === sheetNameKey(name))?.uses;
  const amounts = uses?.uses.filter((use) => use.amount) ?? [];
  const others = amounts.filter((use) => !oneRow(use, row));
  if (others.length === 0) {
    // A name such as a rate goes with the amount of its own record.
    const isRecord = !hides || (named && (amounts.length > 0 || !namesRange(pkg, text)));
    return { kind: isRecord ? 'record' : 'group', others } as const;
  }
  // A balance, or a comparison with another record, such as `C3-C2`.
  const compares = ({ read, sign }: AmountUse) =>
    read.top === read.bottom &&
    amounts.some((u) => oneRow(u, row) && u.read.left === read.left && u.sign !== sign);
  const runs = (use: AmountUse) =>
    use.read.moving !== undefined ||
    (use.read.left <= col && use.read.right >= col) ||
    compares(use);
  return others.some(runs)
    ? ({ kind: 'running', others } as const)
    : ({ kind: 'group', others, uses: hides ? undefined : uses } as const);
}

/** A column of the records of `list`, by its formulas. The formula in the row `without` is left out. */
export function totalColumn(list: CountedList, col: number, without?: number): TotalColumn {
  const { part, name, range, pkg } = list;
  const [header, , last] = range;
  const amounts = new Map<number, 1 | -1>();
  const keys = new Set<number>();
  const kinds = new Set<TotalColumn['kind']>();
  let unclear: string | undefined;
  let blank: TotalColumn['blank'];
  let byKeys = true;
  let size = 0;
  for (const cell of formulasIn(part, col, () => {})) {
    const { row } = cell;
    if (row > last) break;
    if (row <= header || row === without) continue;
    size += 1;
    const { kind, others, uses } = { uses: undefined, ...recordFormula(list, cell) };
    kinds.add(kind);
    if (kind !== 'group') continue;
    const doubt = () => void (unclear ??= `${name}!${formatCellRef(cell)}`);
    if (!uses) doubt();
    else
      for (const use of others) {
        const { left, right } = use.read;
        const typed = (use.keys ?? []).every((key) => {
          const own = cellIn(part, row, key);
          return own !== undefined && plainKey(pkg, own) !== undefined;
        });
        const known = isExact(use, uses) && right - left < MAX_WIDTH;
        if (!known || !typed) {
          const cols = known ? (use.keys ?? []).filter((c) => !isFilled(part, row, c)) : [];
          if (unclear === undefined && cols.length > 0) blank = { row, cols };
          doubt();
          continue;
        }
        for (const key of use.keys ?? []) keys.add(key);
        byKeys &&= !!use.byKeys;
        for (let c = left; c <= right; c += 1) {
          if ((amounts.get(c) ?? use.sign) !== use.sign) doubt();
          amounts.set(c, use.sign!);
        }
      }
  }
  const kind = (['running', 'group', 'record'] as const).find((k) => kinds.has(k)) ?? 'typed';
  return {
    kind,
    amounts,
    keys,
    byKeys,
    size,
    ...(kind === 'group' && unclear !== undefined && { unclear, ...(blank && { blank }) }),
  };
}

/**
 * The columns whose value selects the records of a formula, such as the day in `SUMIF(A:A,A3,C:C)`.
 * The formula can also be another one than a total, so `totalColumn` tells what its column holds.
 */
export function keysOfFormula({ part, name }: CountedList, cell: CellEntry): readonly number[] {
  const { row, col, el } = cell;
  const text = sharedFormulaText(part, cell);
  if (text === undefined) return [];
  const { sheets } = parseCell(el, { text, host: name, row, col });
  const own = sheets.find(({ key }) => key === sheetNameKey(name))?.uses.uses ?? [];
  return own.flatMap((use) => (use.amount ? (use.keys ?? []) : []));
}

/** The most rows on each side of a new row that show which columns hold totals. */
export const NEAR_ROWS = 2000;

/** The columns of the list whose formulas near the row `row` add other records (`group`). */
export function groupColumns(list: CountedList, row: number): readonly number[] {
  const [header, left, last, right] = list.range;
  const kinds = new Map<number, Set<TotalColumn['kind']>>();
  const [top, bottom] = [Math.max(header + 1, row - NEAR_ROWS), Math.min(last, row + NEAR_ROWS)];
  for (const { byCol } of rowsBetween(sheetIndex(list.part), top, bottom) ?? [])
    for (const cell of byCol) {
      if (cell.col < left || cell.col > right || !hasFormula(cell.el)) continue;
      const known = kinds.get(cell.col) ?? new Set();
      kinds.set(cell.col, known);
      if (!known.has('running')) known.add(recordFormula(list, cell).kind);
    }
  return [...kinds].flatMap(([col, k]) => (k.has('group') && !k.has('running') ? [col] : []));
}

/** Whether the search can say later how often `at` counts a new row next to or inside its ranges. */
function uncheckedTotal(list: CountedList, at: PlacedText, row: number): string | undefined {
  const key = sheetNameKey(list.name);
  const own = `${at.host}!${formatCellRef(at)}`;
  const { hides, sheets } = parse(at);
  const isHere = sheetNameKey(at.host) === key;
  // The user clears the cell before the row goes in. A total such as `H4=H2+H3` must not make its own
  // column look like a balance now, and then give another answer after the clear.
  const columnOf = (col: number) =>
    totalColumn(list, col, isHere && at.col === col ? at.row : undefined);
  const cols = new Set<number>();
  for (const { key: sheet, uses } of sheets) {
    if (sheet !== key) continue;
    for (const use of uses.uses) {
      const { top, bottom, left, right } = use.read;
      if (!use.amount || top > row || bottom < row - 1 || right - left >= MAX_WIDTH) continue;
      for (let col = left; col <= right; col += 1) {
        const { kind, unclear } = columnOf(col);
        if (kind !== 'group') continue;
        if (unclear !== undefined) return unclear;
        cols.add(col);
        if (hides || !isExact(use, uses)) return own;
      }
    }
  }
  // With the totals of two columns, one row can need two of them.
  if (cols.size > 1) return own;
  // The cell can be one of the totals itself. That needs an answer only when a formula reads them.
  const [header, left, last, right] = list.range;
  const isTotal = isHere && at.row > header && at.row <= last && at.col >= left && at.col <= right;
  if (!isTotal || !isRead(list, at.col)) return undefined;
  // The user can have cleared the cell, so its noted text is checked too.
  const { kind, others, uses } = { uses: undefined, ...recordText(list, at, parse(at)) };
  if (kind === 'group' && !(uses && others.every((use) => isExact(use, uses)))) return own;
  return columnOf(at.col).unclear;
}

/** The formula and the cell of `EditRefusal.headerTotal`. */
export type HeaderTotal = NonNullable<EditRefusal['headerTotal']>;

const headerTotals = new WeakMap<Element, Map<string, HeaderTotal | undefined>>();

/**
 * One range from the header row with the same result as `at`, when `at` adds each record of the list
 * one time (`sumFromHeader`). The header must hold no number, because the range takes it too. The
 * column must hold amounts, so that a new row only needs its own one.
 */
export function headerTotal(
  list: CountedList,
  at: PlacedText,
  row: number
): HeaderTotal | undefined {
  let known = headerTotals.get(list.part.root);
  if (!known) headerTotals.set(list.part.root, (known = new Map()));
  const key = JSON.stringify([at.host, at.row, at.col, at.text, row]);
  if (!known.has(key)) known.set(key, findHeaderTotal(list, at, row));
  return known.get(key);
}

function findHeaderTotal(list: CountedList, at: PlacedText, row: number): HeaderTotal | undefined {
  const { name, range } = list;
  const [header, , last] = range;
  const sum = partSum(at.text, at.host, name);
  const formula = sum && sumFromHeader(sum, [header, last]);
  if (!sum || formula === undefined) return undefined;
  const { col } = sum;
  // The range would take the cell of the formula itself.
  if (sheetNameKey(at.host) === sheetNameKey(name) && at.col === col && at.row <= last)
    return undefined;
  const column = totalColumn(list, col);
  if (column.kind !== 'typed' && column.kind !== 'record') return undefined;
  // `countRow` gives the row of a typed number too. `SUM` ignores a text in a range (18.17.7.306).
  if (
    textAt(list, header, col) ||
    countRow(list, header, col, column, []).column.rows.includes(header)
  )
    return undefined;
  return { formula: `=${formula}`, cell: `${name}!${formatCellRef({ row, col })}` };
}

/** Whether a formula outside the column `col` of the records adds cells of that column. */
function isRead(list: CountedList, col: number): boolean {
  const [header, , last] = list.range;
  return readersOf(list, col).some(({ uses }) =>
    uses.uses.some(
      ({ amount, read }) =>
        amount && read.left <= col && read.right >= col && read.top <= last && read.bottom > header
    )
  );
}

const blockers = new WeakMap<Element, Map<string, TargetBlocker | undefined>>();

/**
 * Why the user must keep the formula `at` for a new row at `row`: the editor could not say later
 * whether the total counts that row (`uncheckedTotal`). `list` is the sheet before the row goes in.
 */
export function totalBlocker(
  list: CountedList,
  at: PlacedText,
  row: number
): TargetBlocker | undefined {
  let known = blockers.get(list.part.root);
  if (!known) blockers.set(list.part.root, (known = new Map()));
  const key = JSON.stringify([at.host, at.row, at.col, at.text, row]);
  if (!known.has(key)) {
    const causeCell = uncheckedTotal(list, at, row);
    known.set(
      key,
      causeCell === undefined ? undefined : () => ({ unchangeable: 'unclear-total', causeCell })
    );
  }
  return known.get(key);
}

/**
 * The one column of the list where the formula takes a cell of the row `row`, or undefined when it
 * takes none or more than one.
 */
export function columnTaken(list: CountedList, at: PlacedText, row: number): number | undefined {
  const key = sheetNameKey(list.name);
  const own = parse(at).sheets.find(({ key: sheet }) => sheet === key)?.uses.uses ?? [];
  const cols = new Set<number>();
  for (const { amount, read } of own) {
    if (!amount || read.top > row || read.bottom < row) continue;
    if (read.left !== read.right) return undefined;
    cols.add(read.left);
  }
  return cols.size === 1 ? [...cols][0] : undefined;
}

/** Each column can hold the amount. */
const ANY = { has: () => true };

/**
 * Whether the formula `at` takes a cell of the row `row`: its own text names one, or the formulas that
 * it adds surely do.
 */
export function takesRow(list: CountedList, at: PlacedText, row: number): boolean {
  const key = sheetNameKey(list.name);
  const own = parse(at).sheets.find(({ key: sheet }) => sheet === key)?.uses.uses ?? [];
  if (own.some(({ amount, read }) => amount && read.top <= row && read.bottom >= row)) return true;
  return !!new RowCounter(list, row, ANY).text(at)?.size;
}

/** Whether a text reads a cell of any sheet, or can read one. */
export function readsCells(text: string): boolean {
  const read = tokenizeFormula(text);
  return !read.ok || read.tokens.some((t) => ['reference', 'name', 'structured'].includes(t.kind));
}

/** The first row that a text takes from the sheet `name`, and whether a range has one fixed end. */
export function takesFrom(at: PlacedText, name: string) {
  const own = parse(at).sheets.find(({ key }) => key === sheetNameKey(name))?.uses.uses ?? [];
  const reads = own.filter((use) => use.amount).map((use) => use.read);
  if (reads.length === 0) return undefined;
  return {
    top: Math.min(...reads.map((r) => r.top)),
    moves: reads.some((r) => r.moving !== undefined),
  };
}

/** The formula in a cell of the list, or undefined. */
export function textAt(
  { part, name }: CountedList,
  row: number,
  col: number
): PlacedText | undefined {
  const cell = cellIn(part, row, col);
  const text = cell && sharedFormulaText(part, cell);
  return text === undefined ? undefined : { text, host: name, row, col };
}

/** Whether the result surely holds the amounts of the records that a text takes. */
export function addsRows(at: PlacedText): boolean {
  const { hides, sheets } = parse(at);
  return !hides && sheets.every(({ uses }) => uses.uses.every((u) => !u.amount || u.sure));
}

/** How the totals of one column count the new row. */
export interface RowCount {
  /** The number of times, or undefined when it is not certain. */
  readonly times?: number;
  /** The totals of the column that count the row, by row. */
  readonly rows: readonly number[];
}

/** One number for the columns of the amounts, or undefined when they do not agree. */
function timesOf(times: Times | undefined, amounts: TotalColumn['amounts']): number | undefined {
  if (!times) return undefined;
  const all = new Set([...amounts].map(([col, sign]) => (times.get(col) ?? 0) * sign));
  const [only] = all;
  return all.size === 1 ? only : undefined;
}

/** How often each formula of `texts`, and each total in the column `col`, counts the row `row`. */
export function countRow(
  list: CountedList,
  row: number,
  col: number,
  { amounts }: TotalColumn,
  texts: readonly PlacedText[]
): { readonly column: RowCount; readonly texts: readonly (number | undefined)[] } {
  const counter = new RowCounter(list, row, new Set(amounts.keys()));
  const [header, , last] = list.range;
  const rows: number[] = [];
  let sum: number | undefined = 0;
  for (const cell of formulasIn(list.part, col, () => {})) {
    if (cell.row <= header || cell.row > last) continue;
    const n = timesOf(counter.cell(cell.row, col), amounts);
    if (n !== 0) rows.push(cell.row);
    sum = n === undefined || sum === undefined ? undefined : sum + n;
  }
  // A typed total of the new row holds its amount.
  const isTyped = holdsNumber(list.part, row, col);
  if (isTyped) {
    rows.push(row);
    sum = sum === undefined ? undefined : sum + 1;
  }
  const typed = isTyped ? new RowCounter(list, row, new Set([col])) : undefined;
  return {
    column: { rows: rows.sort((a, b) => a - b), ...(sum !== undefined && { times: sum }) },
    texts: texts.map((at) => {
      const n = timesOf(counter.text(at), amounts);
      const own = typed ? typed.text(at) : NONE;
      return n === undefined || !own ? undefined : Math.abs(n + (own.get(col) ?? 0));
    }),
  };
}

/**
 * The formulas outside the column `col` that add its totals, and that the row `row` belongs in: a
 * range takes the row, single cells are on both sides of it, or they are all the totals.
 */
export function totalsOver(list: CountedList, col: number, row: number): readonly PlacedText[] {
  const { part, range } = list;
  const [header, , last] = range;
  const groups = formulasIn(part, col, () => {}).flatMap((c) =>
    c.row > header && c.row <= last && c.row !== row ? [c.row] : []
  );
  return readersOf(list, col).flatMap(({ at, uses }) => {
    const taken = uses.uses.filter(
      (u) => u.amount && u.read.left <= col && u.read.right >= col && isExact(u, uses)
    );
    if (taken.length === 0) return [];
    const covers = taken.some(({ read }) => read.top <= row && read.bottom >= row);
    const rows = groups.filter((r) => taken.some(({ read }) => read.top <= r && read.bottom >= r));
    const isSum = rows.length > 1 && (rows.length === groups.length || spans(rows, row));
    return covers || isSum ? [at] : [];
  });
}

/** The formulas outside the column `col` of the records that name the sheet of the list, and no name. */
function readersOf({ pkg, part, name, range }: CountedList, col: number) {
  const key = sheetNameKey(name);
  const [header, , last] = range;
  const found: { readonly at: PlacedText; readonly uses: FormulaUses }[] = [];
  for (const sheet of workbookIndex(pkg)?.sheets ?? []) {
    const own = xmlPartOf(pkg, sheet.partName);
    if (!own) continue;
    for (const cell of formulasOf(own)) {
      if (own === part && cell.col === col && cell.row > header && cell.row <= last) continue;
      const text = sharedFormulaText(own, cell);
      // A quoted name writes `'` twice, so its text is not searched.
      const named = own === part || key.includes("'") || text?.toUpperCase().includes(key);
      if (text === undefined || !named) continue;
      const at = { text, host: sheet.name, row: cell.row, col: cell.col };
      const { hides, sheets } = parseCell(cell.el, at);
      const uses = sheets.find((s) => s.key === key)?.uses;
      if (!hides && uses) found.push({ at, uses });
    }
  }
  return found;
}

const spans = (rows: readonly number[], row: number) => rows[0]! < row && rows.at(-1)! > row;

/** The text of `at` for the row `row`, with each cell of its own record moved, or undefined. */
function textForRow(list: CountedList, at: PlacedText, row: number): string | undefined {
  const read = tokenizeFormula(at.text);
  if (!read.ok) return undefined;
  let text = '';
  let last = 0;
  for (const token of read.tokens) {
    if (token.kind !== 'reference') continue;
    const { from, to = from, sheet } = token;
    const own = !sheet || sheetNameKey(sheet.sheets[0] ?? '') === sheetNameKey(list.name);
    const isRow = from.row?.index === at.row && to.row?.index === at.row;
    // A row of another sheet can belong to the record too.
    if (!own && !(from.row?.absolute ?? true)) return undefined;
    if (!own || !isRow) continue;
    text += at.text.slice(last, token.start) + referenceWithRows(token, row, row);
    last = token.start + token.text.length;
  }
  return text + at.text.slice(last);
}

/** The formula of the nearest record in a column that `fits`, for the row `row`. */
function nearestText(
  list: CountedList,
  row: number,
  col: number,
  fits: (parsed: Parsed) => boolean
): string | undefined {
  const { part, name, range } = list;
  const near = formulasIn(part, col, () => {})
    .filter((c) => c.row > range[0] && c.row <= range[2] && c.row !== row)
    .sort((a, b) => Math.abs(a.row - row) - Math.abs(b.row - row) || a.row - b.row)[0];
  const text = near && sharedFormulaText(part, near);
  if (!near || text === undefined) return undefined;
  const at = { text, host: name, row: near.row, col };
  return fits(parseCell(near.el, at)) ? textForRow(list, at, row) : undefined;
}

/** The formula that the new row needs in the column `col`, or undefined when it is not certain. */
export function ownTotal(
  list: CountedList,
  row: number,
  col: number,
  column: TotalColumn
): string | undefined {
  const { kind, amounts, byKeys } = column;
  if (kind === 'record') return nearestText(list, row, col, ({ hides }) => !hides);
  if (kind !== 'group') return undefined;
  // The conditional sum of the other records, for the key of the new one.
  if (byKeys) {
    const text = nearestText(list, row, col, ({ sheets }) =>
      sheets.every(({ uses }) => uses.uses.every((u) => !u.amount || u.byKeys))
    );
    const at = text !== undefined && { text, host: list.name, row, col };
    if (at && countRow(list, row, col, column, [at]).texts[0] === 1) return text;
  }
  const cell = (c: number) => formatCellRef({ row, col: c });
  const sum = [...amounts].map(([c, sign]) => `${sign < 0 ? '-' : '+'}${cell(c)}`).join('');
  return sum.replace(/^\+/, '');
}

/** How the total in a deleted record must change before it can go to another record. */
export interface MovedTotal {
  /** The 0-based row that its formula must not name. */
  readonly row: number;
  /** An empty cell of a record in the same group, and the formula for it. */
  readonly to?: { readonly row: number; readonly text: string };
}

/**
 * What the formula `at` of a record needs in another record, or undefined when the same text is
 * right there. A reference to the row alone, such as the key in `SUMIF(A:A,A3,C:C)`, would refuse the
 * delete again. The next record takes the formula with its own key when both have the same one.
 */
export function movedTotal(
  list: CountedList,
  at: PlacedText,
  isShown: (row: number) => boolean
): MovedTotal | undefined {
  const { part, pkg, name, range } = list;
  const { row, col } = at;
  const own = parse(at).sheets.find(({ key }) => key === sheetNameKey(name))?.uses.uses ?? [];
  if (!own.some((use) => oneRow(use, row))) return undefined;
  const keys = [...new Set(own.flatMap((use) => (use.byKeys ? (use.keys ?? []) : [])))];
  const amounts = own.filter((use) => use.amount);
  if (keys.length > 0 && amounts.every((use) => use.byKeys))
    for (const next of [row - 1, row + 1]) {
      if (next <= range[0] || next > range[2] || !isShown(next)) continue;
      if (isFilled(part, next, col)) continue;
      const same = keys.every((c) => {
        const [a, b] = [cellIn(part, row, c), cellIn(part, next, c)];
        const [x, y] = [a && plainKey(pkg, a), b && plainKey(pkg, b)];
        return x !== undefined && y !== undefined && keysMatch(x, y) === true;
      });
      const text = same ? textForRow(list, at, next) : undefined;
      if (text !== undefined) return { row, to: { row: next, text } };
    }
  return { row };
}
