// The records of a filtered list (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) that a
// change of a key takes out of the totals of the workbook, or counts there twice.
//
// `Bank!D3=SUMIF(A:A,A3,C:C)` (18.17.7.307) is the total of a day, and `Report!B2=SUM(Bank!D2:D6)`
// adds these totals. A payment in row 2 of the same day needs no total of its own. When its date
// changes to a day with no total, nothing counts it, and the report shows no error. A new record
// stays noted for this (`filter-row-added.ts`), but a file keeps no note. So this module compares
// the workbook before and after a change of a key. No stored result is read, and no formula is
// evaluated.
//
// The change itself is the evidence. A record gives a notice only when all of this is certain
// (`countRow`):
//
// - Before the change, the totals of the column counted the record one time, and a formula that adds
//   them had it one time. A record that no total counted before, such as an opening amount, says
//   nothing. Neither does a formula that already left it out, such as a control total.
// - After the change, they count it never or more than once, or a key is empty.
//
// The cell can also be the key of a total. `SUMIF(A:A,A3,C:C)` leaves the other records of the old
// day when A3 changes. So for a record with a total, the other records with its key are compared too.
//
// The rows go to the notice for new rows (`checkStep`), which follows the next changes.
//
// Work: a change reads the formulas near its row one time, to know which columns hold keys. That
// answer goes on to the next revision while no formula is entered, so a change of another column
// costs one lookup. A changed key reads the column of its totals before and after, and only a record
// that they do not count one time reads the formulas of the workbook. The search for other records
// visits each stored record of the list one time. While a notice shows, a value that replaces another
// one outside the key columns keeps its answer (`keepChecks`). Nothing loops over the rows that a reference names.

import {
  attr,
  cellKey,
  child,
  parseCellRef,
  sharedFormulaText,
  sheetByName,
  sheetIndex,
  sheetNameKey,
  textOf,
  workbookIndex,
  xmlPartOf,
  type CellEntry,
  type StoreChange,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { keysMatch, plainKey } from '../store/structure/typed-keys.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import { keepChecks, MAX_ADDED, type Added } from './filter-row-added.ts';
import {
  countRow,
  isFilled,
  keysOfFormula,
  NEAR_ROWS,
  textAt,
  totalColumn,
  totalsOver,
  type CountedList,
  type TotalColumn,
} from './filter-row-counts.ts';
import { movesCells } from './filter-row-edits.ts';
import { listRange } from './filter-row-guide.ts';
import type { AddedRow } from './filter-row-progress.ts';

/** The most records of one change whose keys are compared. */
const MAX_CHANGED = 32;
/** The most formulas that the counts of one change read, after the first count. */
const MAX_COUNTS = 50_000;
/** The rows that share one answer of `keyColumns`. */
const BLOCK = 1000;

type Op = StoreChange['ops'][number];

/** The key columns of each column with totals, by the column of the totals. */
type KeyColumns = ReadonlyMap<number, ReadonlySet<number>>;
const NO_KEYS: KeyColumns = new Map();

interface KnownKeys {
  readonly left: number;
  readonly right: number;
  readonly blocks: Map<number, KeyColumns>;
}
const knownKeys = new WeakMap<XmlPart, KnownKeys>();

/** The key columns of the totals near the row `row` of `list`. */
function keyColumns(list: CountedList, row: number): KeyColumns {
  const { part, range } = list;
  const [, left, , right] = range;
  let known = knownKeys.get(part);
  if (known?.left !== left || known.right !== right)
    knownKeys.set(part, (known = { left, right, blocks: new Map() }));
  const block = Math.floor(row / BLOCK);
  let keys = known.blocks.get(block);
  if (!keys) known.blocks.set(block, (keys = readKeyColumns(list, block * BLOCK)));
  return keys;
}

function readKeyColumns(list: CountedList, start: number): KeyColumns {
  const { part, range } = list;
  const [header, left, last, right] = range;
  const found = new Map<number, Set<number>>();
  /** A filled column repeats one form, so one formula of each form is read. */
  const seen = new Set<string>();
  const top = Math.max(header + 1, start - NEAR_ROWS);
  const bottom = Math.min(last, start + BLOCK - 1 + NEAR_ROWS);
  for (const { byCol } of rowsBetween(sheetIndex(part), top, bottom) ?? [])
    for (const cell of byCol) {
      if (cell.col < left || cell.col > right) continue;
      const f = child(cell.el, 'x:f');
      if (!f) continue;
      const own = textOf(f);
      if (own !== '' && !hasKeys(own)) continue;
      const row = `${cell.row + 1}`;
      const text = own.replace(/\d+/g, (n) => (n === row ? '=' : '#'));
      const form = `${cell.col} ${own === '' ? (attr(f, 'si') ?? '') : text}`;
      if (seen.has(form)) continue;
      seen.add(form);
      if (own === '' && !hasKeys(sharedFormulaText(part, cell) ?? '')) continue;
      const keys = keysOfFormula(list, cell);
      if (keys.length === 0) continue;
      found.set(cell.col, new Set([...(found.get(cell.col) ?? []), ...keys]));
    }
  return found.size > 0 ? found : NO_KEYS;
}

/** Whether a text can have a conditional sum. */
const hasKeys = (text: string) => /SUMIF/i.test(text);

/** The ops that enter no formula. A formula that goes away leaves a key column too many. */
const KEEPS_KEYS: ReadonlySet<string> = new Set<Op['op']>([
  'applyFormat',
  'clearFormats',
  'clearValues',
  'dropCalcChain',
  'setCellFormatIndex',
  'setDimension',
  'setFittedRowHeights',
  'setFullCalcOnLoad',
]);
const keepsKeys = (op: Op) =>
  op.op === 'setCellValue' ? op.value.type !== 'formula' : KEEPS_KEYS.has(op.op);

/** A list with changed cells, before and after the change. */
interface Changed {
  readonly was: CountedList;
  readonly now: CountedList;
  /** The rows with a changed key, by the column of the totals. */
  readonly rows: Map<number, Set<number>>;
  /** The ops wrote a key cell of a record, also with the same key. */
  keyed: boolean;
}

function changedList(before: XlsxPackage, after: XlsxPackage, sheet: string): Changed | null {
  const index = workbookIndex(before);
  const entry = index && sheetByName(index, sheet);
  const listOf = (pkg: XlsxPackage): CountedList | undefined => {
    const part = xmlPartOf(pkg, entry?.partName);
    const range = part && listRange(part);
    return part && range && entry ? { pkg, part, name: entry.name, range } : undefined;
  };
  const [was, now] = [listOf(before), listOf(after)];
  return was && now ? { was, now, rows: new Map(), keyed: false } : null;
}

/** The typed key of a cell (`plainKey`). */
function keyAt({ pkg, part }: CountedList, row: number, col: number) {
  const cell = sheetIndex(part).cells.get(cellKey(row, col));
  return cell && plainKey(pkg, cell);
}

/** Note the records of the range `ref` whose keys changed. */
function noteRange(list: Changed, ref: string): void {
  const { was, now, rows } = list;
  const [from, to = from] = ref.split(':').map(parseCellRef);
  const [header, , last] = was.range;
  if (!from || !to || to.row <= header || from.row > last) return;
  const note = (row: number) => {
    for (const [total, keys] of keyColumns(was, row))
      for (const col of keys) {
        if (col < from.col || col > to.col) continue;
        list.keyed = true;
        const own = rows.get(total) ?? new Set();
        if (own.has(row) || own.size >= MAX_CHANGED) continue;
        const [a, b] = [keyAt(was, row, col), keyAt(now, row, col)];
        if (a === undefined || (b !== undefined && keysMatch(a, b) === true)) continue;
        rows.set(total, own.add(row));
      }
  };
  if (from.row === to.row) return note(from.row);
  // Only the records that exist, never the rows that the range names.
  const [top, bottom] = [Math.max(from.row, header + 1), Math.min(to.row, last)];
  for (const { row } of rowsBetween(sheetIndex(was.part), top, bottom) ?? []) note(row);
}

const holdsAmount = (byCol: readonly CellEntry[], { amounts }: TotalColumn) =>
  byCol.some(
    ({ col, el }) =>
      amounts.has(col) &&
      (child(el, 'x:f') !== undefined ||
        ((attr(el, 't') ?? 'n') === 'n' && textOf(child(el, 'x:v')) !== ''))
  );

/** The first other records with an amount and with the keys of the row `row`. */
function sameDay(list: CountedList, row: number, column: TotalColumn): readonly number[] {
  const keys = [...column.keys].map((col) => ({ col, key: keyAt(list, row, col) }));
  if (keys.length === 0 || keys.some(({ key }) => key === undefined)) return [];
  const [header, , last] = list.range;
  const found: number[] = [];
  for (const record of rowsBetween(sheetIndex(list.part), header + 1, last) ?? []) {
    const { byCol } = record;
    if (record.row === row) continue;
    const same = keys.every(({ col, key }) => {
      const cell = byCol.find((c) => c.col === col);
      const own = cell && plainKey(list.pkg, cell);
      return own !== undefined && keysMatch(key!, own) === true;
    });
    if (same && holdsAmount(byCol, column)) found.push(record.row);
    // The changed record is noted too.
    if (found.length === MAX_ADDED - 1) break;
  }
  return found;
}

/** The records of a list that its totals counted one time before the change, and not after it. */
function wrongRows({ was, now, rows }: Changed, isNoted: (row: number) => boolean): AddedRow[] {
  const found = new Map<number, AddedRow>();
  let budget = MAX_COUNTS;
  for (const [col, own] of rows) {
    const column = totalColumn(was, col);
    const next = totalColumn(now, col);
    if (column.kind !== 'group' || column.unclear !== undefined || next.kind !== 'group') continue;
    // A doubt after the change is no evidence, but an empty key of a total is.
    if (next.unclear !== undefined && !next.blank) continue;
    const isWrong = (row: number): boolean => {
      if (countRow(was, row, col, column, []).column.times !== 1) return false;
      if (next.blank) return true;
      const { times } = countRow(now, row, col, next, []).column;
      return times === undefined
        ? [...next.keys].some((key) => !isFilled(now.part, row, key))
        : times !== 1;
    };
    const check = (row: number) => {
      if (found.size >= MAX_ADDED || found.has(row) || isNoted(row) || budget < 0) return;
      budget -= 2 * column.size;
      if (!isWrong(row)) return;
      const left = leftOut(was, row, col, column);
      if (left) found.set(row, { row, left, asked: [], review: [], changed: true });
    };
    for (const row of own) {
      if (found.size >= MAX_ADDED || budget < 0) break;
      check(row);
      // The other records of the old day lose their total, and the ones of the new day get two. One
      // record with two totals is enough: each of them needs the same step.
      if (textAt(was, row, col) === undefined) continue;
      const hasAmount = [...column.amounts.keys()].some((c) => isFilled(now.part, row, c));
      const names = hasAmount && (found.has(row) || isNoted(row));
      for (const list of names ? [was] : [was, now])
        for (const other of sameDay(list, row, column)) check(other);
    }
  }
  return [...found.values()];
}

/**
 * The formulas over the totals in `col` that did not have the row `row` one time, or undefined when
 * no formula had it.
 */
function leftOut(
  list: CountedList,
  row: number,
  col: number,
  column: TotalColumn
): AddedRow['left'] | undefined {
  const totals = totalsOver(list, col, row);
  const { texts } = countRow(list, row, col, column, totals);
  if (!texts.includes(1)) return undefined;
  const index = workbookIndex(list.pkg);
  return totals.flatMap((at, k) => {
    const partName = index && sheetByName(index, at.host)?.partName;
    return texts[k] === 1 || !partName ? [] : [{ partName, row: at.row, col: at.col }];
  });
}

/**
 * Whether the ops only replace values of other rows of `list`, and no key. A total counts the same
 * records after them. An empty cell can matter to `IF(C3="","",SUM(C2:C3))`.
 */
function replacesOthers({ was: list, keyed }: Changed, ops: readonly Op[], row: number): boolean {
  const { part } = list;
  if (keyed) return false;
  return ops.every((op) => {
    if (op.op !== 'setCellValue') return op.op !== 'clearValues' && KEEPS_KEYS.has(op.op);
    const at = parseCellRef(op.ref);
    if (!at || at.row === row || op.value.type === 'formula' || op.value.type === 'empty')
      return false;
    if (sheetNameKey(op.sheet) !== sheetNameKey(list.name)) return false;
    return isFilled(part, at.row, at.col) && textAt(list, at.row, at.col) === undefined;
  });
}

/** `added` with the records whose totals the ops made wrong. `after` is the workbook after them. */
export function withChangedRows(
  added: Added | null,
  before: XlsxPackage,
  after: XlsxPackage,
  ops: StoreChange['ops']
): Added | null {
  // A row or column edit changes no key, and its places are not the ones of `before`.
  if (ops.some(movesCells)) return added;
  const lists = new Map<string, Changed | null>();
  for (const op of ops) {
    if (op.op !== 'setCellValue' && op.op !== 'clearValues') continue;
    let own = lists.get(op.sheet);
    if (own === undefined) lists.set(op.sheet, (own = changedList(before, after, op.sheet)));
    if (own) noteRange(own, op.ref);
  }
  const keeps = ops.every(keepsKeys);
  let next = added;
  for (const own of lists.values()) {
    if (!own) continue;
    const { part } = own.was;
    const known = keeps ? knownKeys.get(part) : undefined;
    if (known) knownKeys.set(own.now.part, { ...known, blocks: new Map(known.blocks) });
    if (own.rows.size === 0) {
      if (next?.partName === part.partName)
        keepChecks(next, [before, after], (row) => replacesOthers(own, ops, row));
      continue;
    }
    const old = next?.partName === part.partName && !next.notice.closed ? next : null;
    const rows = wrongRows(own, (row) => !!old?.rows.some((r) => r.row === row));
    if (rows.length === 0) continue;
    next = {
      notice: old?.notice ?? { closed: false },
      partName: part.partName,
      rows: [...(old?.rows ?? []), ...rows].slice(-MAX_ADDED),
    };
  }
  return next;
}
