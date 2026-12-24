// Which new values make a row directly below a worksheet filter an entry that the list leaves out
// (`filter-row-notices.ts`). `x:autoFilter/@ref` (`CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) does
// not name that row, so a total that ends at the last record misses its amount.
//
// The cell counts, not the row: a user can type the date and the name before the amount. A value
// counts when its cell (`x:c`, `CT_Cell`, 18.3.1.4) held no number and no formula, and when it is:
//
// - a number in a row that held nothing in the filter columns, or
// - a number or a formula (`x:f`, `CT_CellFormula`, 18.3.1.40) in a column whose records hold
//   numbers or formulas, when the row is not a total of the list.
//
// A formula can also be a total, a balance or a link, and these are no new amounts. Its text shows
// that, and no formula is evaluated. A formula that reads records of the list is a total or a
// balance. One that reads a single typed amount, such as `C5`, repeats that amount. A formula that
// joins text (`&`, 18.17.2.2), or that is only a string constant (18.17.2.1), gives text.
//
// A formula can also repeat the amounts of the new rows, or link to a total on another sheet
// (`filter-row-totals.ts`). A subtotal such as `=SUM(C6:C8)` ends the entries. When the text does not
// show whether a formula is a total, its row stays an entry and is `unclear`. A row can hold such a
// formula beside its own amount, as an opening balance: `D8=D7+C7` beside a number in C8. The
// formula reads the column of that amount, so the row is an entry.
//
// A saved workbook can already hold such entries, and the notice of an earlier session is gone. So
// an amount further down counts too when each row between the list and it is an entry: a row
// (`x:row`, `CT_Row`, 18.3.1.73) with an amount in a column of amounts, and no total of the list
// (`joinsEntries`). An empty row, a note, a heading or a total ends that run, so the rows after it
// are other content. The same run goes on below the new amount: a user can complete a row above a
// payment that is in already (`entriesBelow`).
//
// Work: the cells of one row, one text for each of its formulas, the cells that a formula leads to
// (at most `MAX_FOLLOWED` for a change), and the records of a column up to its first number. The run is read from the new amount upwards, at most `MAX_ENTRY_ROWS` rows, and
// one change reads no run again that ended. Below the last new row, one change reads the run once,
// also at most `MAX_ENTRY_ROWS` rows, and it says when that limit stopped it.

import {
  attr,
  cellKey,
  child,
  children,
  intAttr,
  sharedFormulaText,
  sheetIndex,
  sheetNameKey,
  textOf,
  workbookIndex,
  xmlPartOf,
  type CellInput,
  type Element,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { tokenizeFormula } from '../store/formula/tokenizer.ts';
import { readsOf, type ReferenceContext } from '../store/structure/references.ts';
import type { RecordRead } from '../store/structure/record-cells.ts';
import { rowRecordOf, rowsBetween } from '../store/workbook/sheet-index.ts';
import type { CellEntry, SheetIndex } from '../store/workbook/sheet-index.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import { readTotal, type TotalRead, type TotalSheet } from './filter-row-totals.ts';

/** The most rows of a run that one change reads above a new amount, and again below it. */
export const MAX_ENTRY_ROWS = 1000;

/** Whether a cell holds a value or a formula. */
export const hasData = (el: Element): boolean => el.children.some((n) => n.type === 'element');

/** Whether a cell holds a formula or a number. `x:c/@t` is `n` by default (`ST_CellType`, 18.18.11). */
const isAmount = (el: Element): boolean =>
  !!child(el, 'x:f') || (!!child(el, 'x:v') && (attr(el, 't') ?? 'n') === 'n');

/** A sheet with a filter, in the package before or after a change. */
export interface FilterSheet extends TotalSheet {
  /** Whether the records of a column hold a number or a formula, for each column that was read. */
  readonly amounts: Map<number, boolean>;
  /** The 0-based entries with a formula that can be a total. */
  unclear?: Set<number>;
  /** The last row that ended a run of entries (`joinsEntries`), 0-based. */
  runEnd?: number;
}

/** The filter `range` of the sheet `name` in `pkg`, for the reads of one change. */
export const filterSheet = (
  pkg: XlsxPackage,
  part: XmlPart,
  name: string,
  range: TableRange
): FilterSheet => ({ pkg, part, name, range, amounts: new Map() });

/** The text of a defined name that a formula on the sheet `position` reads. */
function definedText(pkg: XlsxPackage, name: string, position: number): string | undefined {
  const index = workbookIndex(pkg);
  const root = index && xmlPartOf(pkg, index.mainPart)?.root;
  let found: Element | undefined;
  for (const el of children(child(root, 'x:definedNames'), 'x:definedName')) {
    if (sheetNameKey(attr(el, 'name') ?? '') !== sheetNameKey(name)) continue;
    const scope = intAttr(el, 'localSheetId');
    // A name of the sheet hides the name of the workbook (`CT_DefinedName`, 18.2.5).
    if (scope === position) return textOf(el);
    if (scope === undefined) found ??= el;
  }
  return found && textOf(found);
}

/** What a cell below the list gives. A `total` reads the records of the list. */
interface CellRead {
  readonly kind: TotalRead['kind'] | 'total' | 'other';
  /** The filter columns that a formula reads. */
  readonly cols: ReadonlySet<number>;
}
const NO_COLS: ReadonlySet<number> = new Set();
const AMOUNT: CellRead = { kind: 'amount', cols: NO_COLS };
const TOTAL: CellRead = { kind: 'total', cols: NO_COLS };
const OTHER: CellRead = { kind: 'other', cols: NO_COLS };

/**
 * What a formula in the row `row`, below the list, gives. With `full`, a total of the list has its
 * columns too.
 */
function formulaKind(sheet: FilterSheet, text: string, row: number, full = false): CellRead {
  const read = tokenizeFormula(text);
  if (!read.ok) return OTHER;
  const { pkg, name, range } = sheet;
  const key = sheetNameKey(name);
  const position = workbookIndex(pkg)?.sheets.find((s) => s.partName === sheet.part.partName);
  // The reads do not depend on the edit.
  const edit = { axis: 'rows', kind: 'insert', at: 0, count: 1 } as const;
  const context: ReferenceContext = { edit, sheet: key, host: key, order: new Map() };
  const reads: RecordRead[] = [...readsOf(text, context)];
  const named: (string | undefined)[] = [];
  for (const token of read.tokens) {
    if (token.kind !== 'name' || token.sheet) continue;
    const own = definedText(pkg, token.text, position?.index ?? -1);
    named.push(own);
    if (own !== undefined) reads.push(...readsOf(own, { ...context, host: undefined }));
  }
  const [top, left, bottom, right] = range;
  const inList = reads.filter((r) => r.left <= right && r.right >= left);
  const records = inList.filter((r) => r.bottom > top && r.top <= bottom);
  let ofList = false;
  if (records.length > 0) {
    if (inList.some((r) => r.top <= row && r.bottom >= row)) return OTHER;
    const [only] = records;
    const cell =
      records.length === 1 && only!.top === only!.bottom && only!.left === only!.right
        ? sheetIndex(sheet.part).cells.get(cellKey(only!.top, only!.left))?.el
        : undefined;
    ofList = !cell || !!child(cell, 'x:f');
    if (ofList && !full) return TOTAL;
    const others = read.tokens.filter((t) => t.kind === 'reference' || t.kind === 'name');
    if (!ofList && others.length === 1) return AMOUNT;
  } else {
    const joins = read.tokens.some((t) => t.kind === 'operator' && t.text === '&');
    const constant = read.tokens.every((t) => t.kind === 'string' || t.kind === 'space');
    if (joins || constant) return OTHER;
  }
  const total = readTotal(sheet, text, named, row);
  return ofList ? { kind: 'total', cols: total.cols } : total;
}

/** Whether a record of the list holds a number or a formula in the column `col`. */
function holdsAmounts({ part, range, amounts }: FilterSheet, col: number): boolean {
  const known = amounts.get(col);
  if (known !== undefined) return known;
  let found = false;
  for (const { byCol } of rowsBetween(sheetIndex(part), range[0] + 1, range[2]) ?? []) {
    const el = byCol.find((c) => c.col === col)?.el;
    if (el && (found = isAmount(el))) break;
  }
  amounts.set(col, found);
  return found;
}

/** The cells of a row that hold data in the filter columns. */
const heldIn = (cells: readonly CellEntry[] | undefined, range: TableRange): readonly CellEntry[] =>
  (cells ?? []).filter((c) => c.col >= range[1] && c.col <= range[3] && hasData(c.el));

/** A new value for the cell in the column `col`, with what its formula gives. */
interface Entered {
  readonly col: number;
  readonly read?: CellRead;
}

/**
 * What the cells `held` of the row `row` give, with `entered` in place of its cell: a total of the
 * list, a subtotal of other rows, an amount, or nothing of these. An `amount` whose formula can be
 * a total is noted in `FilterSheet.unclear`. `before` tells whether `held` alone has an amount.
 * With `full`, a total of the list has the rule of the other totals: it can be the opening balance
 * of a row with its own amount.
 */
function rowKind(
  sheet: FilterSheet,
  held: readonly CellEntry[],
  row: number,
  entered?: Entered,
  full = false
): { readonly kind: 'amount' | 'subtotal' | 'total' | 'other'; readonly before: boolean } {
  /** The columns with an amount that is no total. */
  const own: number[] = [];
  const totals: CellRead[] = [];
  let before = false;
  const add = (col: number, read: CellRead) => {
    if (read.kind === 'amount') own.push(col);
    else if (read.kind !== 'other') totals.push(read);
  };
  for (const cell of held) {
    if (cell.col === entered?.col) continue;
    const text = child(cell.el, 'x:f') && (sharedFormulaText(sheet.part, cell) ?? '');
    const read =
      text !== undefined ? formulaKind(sheet, text, row, full) : isAmount(cell.el) ? AMOUNT : OTHER;
    if (read.kind === 'total' && !full) return { kind: 'total', before };
    before ||= read.kind === 'amount' || read.kind === 'repeat';
    add(cell.col, read);
  }
  if (entered) add(entered.col, entered.read ?? AMOUNT);
  const open = totals.filter(({ cols }) => !own.some((col) => cols.has(col)));
  if (open.some((r) => r.kind === 'subtotal')) return { kind: 'subtotal', before };
  if (open.length > 0) (sheet.unclear ??= new Set()).add(row);
  return { kind: open.length > 0 || own.length > 0 ? 'amount' : 'other', before };
}

/**
 * Whether `value` puts a new amount in the cell at `row` and `col`, below the list: the `first`
 * amount of the row, or the `next` one. A `subtotal` is a new total of the rows above it.
 * Undefined for each other value.
 */
export function entersAmount(
  sheet: FilterSheet,
  { row, col }: { readonly row: number; readonly col: number },
  value: CellInput
): 'first' | 'next' | 'subtotal' | undefined {
  if (value.type !== 'number' && value.type !== 'formula') return undefined;
  const { part, range } = sheet;
  if (col < range[1] || col > range[3]) return undefined;
  const held = heldIn(rowRecordOf(sheetIndex(part), row)?.byCol, range);
  const old = held.find((c) => c.col === col && isAmount(c.el));
  if (old && !child(old.el, 'x:f')) return undefined;
  if (value.type === 'number' && held.length === 0) return 'first';
  if (!holdsAmounts(sheet, col)) return undefined;
  const kindOf = (text: string | undefined) => formulaKind(sheet, text ?? '', row);
  // An amount in place of an amount is no new one. In place of a total, it is.
  const was = old && kindOf(sharedFormulaText(part, old)).kind;
  if (old && was !== 'subtotal' && was !== 'total') return undefined;
  const read = value.type === 'formula' ? kindOf(value.text) : undefined;
  if (read?.kind === 'total' || read?.kind === 'other') return undefined;
  const { kind, before } = rowKind(sheet, held, row, { col, ...(read && { read }) });
  if (kind === 'subtotal') return read?.kind === kind && !old ? kind : undefined;
  return kind === 'total' ? undefined : before ? 'next' : 'first';
}

/** Whether the row `row` is an entry that the list leaves out. */
function isEntry(sheet: FilterSheet, index: SheetIndex, row: number): boolean {
  const held = heldIn(rowRecordOf(index, row)?.byCol, sheet.range);
  if (held.length === 0 || rowKind(sheet, held, row).kind !== 'amount') return false;
  // Not a tail call: the work checks read this function from the call stack.
  const counts = held.some((c) => isAmount(c.el) && holdsAmounts(sheet, c.col));
  return counts;
}

/**
 * Read the changed rows `rows` again, of the noticed rows `first` to `last`. Returns the new last
 * row, without subtotals at the end, and each of `rows` that can be a total. When all rows are
 * subtotals, the new last row is above `first`.
 */
export function checkRows(
  sheet: FilterSheet,
  [first, last]: readonly [number, number],
  rows: Iterable<number>
): { readonly last: number; readonly unclear: ReadonlySet<number> } {
  const index = sheetIndex(sheet.part);
  const unclear = new Set<number>();
  const subtotals = new Set<number>();
  for (const row of rows) {
    if (row < first || row > last) continue;
    sheet.unclear?.delete(row);
    const held = heldIn(rowRecordOf(index, row)?.byCol, sheet.range);
    const { kind } = rowKind(sheet, held, row, undefined, true);
    if (kind === 'subtotal') subtotals.add(row);
    if (kind === 'subtotal' || sheet.unclear?.has(row)) unclear.add(row);
  }
  let end = last;
  while (end >= first && subtotals.has(end)) end -= 1;
  return { last: end, unclear };
}

/** Whether each row from `start` to the one above `row` is an entry that the list leaves out. */
export function joinsEntries(sheet: FilterSheet, start: number, row: number): boolean {
  if (row <= start) return row === start;
  const { part, runEnd = -1 } = sheet;
  if (row - start > MAX_ENTRY_ROWS || (runEnd >= start && runEnd < row)) return false;
  const index = sheetIndex(part);
  for (let r = row - 1; r >= start; r -= 1) {
    if (isEntry(sheet, index, r)) continue;
    sheet.runEnd = r;
    return false;
  }
  return true;
}

/**
 * The number of entries directly below the row `last`, when that row is an entry too. A result of
 * `MAX_ENTRY_ROWS` means that the reader stopped there, so more entries can follow.
 */
export function entriesBelow(sheet: FilterSheet, last: number): number {
  const index = sheetIndex(sheet.part);
  let count = 0;
  while (count < MAX_ENTRY_ROWS && isEntry(sheet, index, last + count + 1)) {
    // Most changes have nothing below them, so the row itself comes second.
    if (count === 0 && !isEntry(sheet, index, last)) return 0;
    count += 1;
  }
  return count;
}
