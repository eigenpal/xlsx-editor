// Two notices about new rows of a list with a worksheet filter (`x:autoFilter`, `CT_AutoFilter`,
// ECMA-376 Part 1, 18.3.1.2). Neither one changes the workbook.
//
// The steps of a refused insert. The store refuses a new record when a formula can be wrong after it
// (`filter-record-chain`, `filter-range-start`, `filter-range-end`). The message names a cell, often
// on another sheet, and a refusal ends with the next selection. So the steps stay in a notice while
// the user goes to that cell, and the notice follows the workbook. It never repeats a step that is
// done:
//
// - `change`: the named cell still holds the formula (`x:c/x:f`, 18.3.1.40) that refused the row. When
//   the user cannot change it, such as a locked cell, the row cannot go in. The step then says why,
//   and names the cells that the earlier steps emptied, because they need their formulas again. A
//   defined name (18.2.5) that refuses the row after a cell is such a step too.
// - `insert`: that cell is empty or holds another formula, so the row can go in.
// - `fill`: a row is in, and a cell that the steps emptied is still empty. The rows have moved, so
//   this step asks whether the new amount belongs in the cell, and gives the formula for each
//   answer with the new row numbers when they are certain (`insert-formulas.ts`). A cell that adds
//   other emptied cells comes after them.
// - `check`: no cell waits, and a total counts the new row never or twice (`filter-row-added.ts`).
//   It also comes with no insert, when a change of a key, such as a date, takes a row out of the
//   total that counted it (`filter-row-changed.ts`).
// When the editor cannot suggest a formula, it also checks whether the entered formula includes the row.
//
// These formulas are for one new row. A second one next to it would be left out of them, and no
// formula is there to refuse it. So the editor refuses the next record until the emptied cells have
// their formulas again (`filter-row-guard.ts`), also when the user closed the notice.
//
// The formula can need a value of the new row in a cell that the user cannot fill, such as a balance
// in a hidden column (`filter-row-target.ts`). The first step then says why, and no cell is cleared.
//
// A link to the named cell can be an opening balance. No refusal names it, so the steps do.
//
// It ends when no such cell is empty after the insert, when the user closes it, when undo puts back
// the formulas that the user cleared for the row, and when the sheet is gone. A second refusal at the
// same place adds its cell. One at another place starts again, but keeps the cells that are still
// empty. A change of rows, columns or sheet names moves the named cell and the text of its formula.
//
// The rows below the filter. `x:autoFilter/@ref` (`ST_Ref`, 18.18.62) names the filtered rows, and a
// row directly below the last one is not in it. So a payment there is in no filter result and in no
// total that ends at the last record. The notice says so, and says where a record goes. It comes
// with an insert there, and with a new amount typed or pasted into an empty cell there, also after
// the date and the name (`filter-row-amounts.ts`). The file keeps no notice. So a new amount also
// takes in the entries that a saved workbook already holds between the list and its row. Each
// change of the noticed rows also takes in the entries directly below them (`withEntriesBelow`),
// because a user can complete a row above a payment that is in already. A subtotal of these rows is
// no record, so it ends them, also when a formula makes one of the last noticed row (`checkRows`).
// A formula that can be a total stays in the notice, which then asks the user to check it. The
// notice stays while the user fills the row. It ends when the row loses its data, when another
// change leaves it empty, when the filter no longer ends directly above it, and when the user
// closes it. A closed notice stays closed for the next amounts of the same rows. The first amount
// of a row, or one more row, inserted, typed or pasted, starts a new notice. Each list keeps its
// own rows, so an entry in one list does not change the notice of another.
//
// Undo and redo bring back the state of their step. The state of a step goes with its history entry.
// A refusal has no entry. So steps that are newer than an entry stay when that entry is undone or
// done again, also beside a cell that the step empties. When the entry moved rows or columns, the
// steps move with them, or end when the named cell is not there. Each state of one notice shares one
// `Notice` object, so a close reaches all of them at once. The other notice, and a later one, keep
// their steps.
//
// Work: one lookup of the filter for each sheet that the ops write, of each named cell, and of the
// rows that exist in each noticed span up to the first data. An amount below the filter also reads
// its row, the run of entries above it, and the records of its column up to the first number. A
// change of the noticed rows also reads the run below them. Each run has the same limit of rows. A
// formula in a noticed row, and a change of an unclear one, reads that row again. Nothing loops over
// the rows that a reference names.

import {
  attr,
  cellKey,
  child,
  formatCellRef,
  parseCellRef,
  sheetByName,
  sheetIndex,
  sheetNameKey,
  textOf,
  workbookIndex,
  xmlPartOf,
  type Element,
  type OpRejection,
  type StoreChange,
  type TransactResult,
  type WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../store/index.ts';
import { historyDepth } from '../store/store/history-depth.ts';
import { movePosition, moveSpan, type AxisEdit } from '../store/structure/axis.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import {
  checkRows,
  entersAmount,
  entriesBelow,
  filterSheet,
  hasData,
  joinsEntries,
  MAX_ENTRY_ROWS,
  type FilterSheet,
} from './filter-row-amounts.ts';
import {
  definedNamesOf,
  listRange,
  neededColumns,
  sameNames,
  unchangeableOf,
} from './filter-row-guide.ts';
import { axisEditOf, editsRecord, movesCells, renames } from './filter-row-edits.ts';
import { withChangedRows } from './filter-row-changed.ts';
import { againForms, changedForms, movedText, plainFormula } from './insert-formulas.ts';
import { refusalOf } from './cell-input.ts';
import { totalColumn } from './filter-row-counts.ts';
import {
  countedList,
  movedAdded,
  nextCells,
  notedBlocker,
  notedHeaderTotal,
  oldTextCells,
  shownCheck,
  shownTotals,
  withAnswers,
  withoutSettled,
  type Added,
} from './filter-row-added.ts';
import type { InsertSteps, RowsBelowFilter, Waiting } from './filter-row-model.ts';
import {
  afterSheetOp,
  followCut,
  movedCell,
  movesFormula,
  refsOf,
  sameList,
  sameSteps,
  shownFormulas,
  withoutForms,
  type NamedCell,
  type Notice,
  type Steps,
} from './filter-row-steps.ts';
import { coversCell, targetBlocker, type TargetBlocker } from './filter-row-target.ts';

export type { CellFormulas, InsertSteps, RowsBelowFilter, RowTotals } from './filter-row-model.ts';

interface Below {
  /** The rows stay noted after a close, so that their next amounts give no notice. */
  readonly notice: Notice;
  readonly partName: string;
  /** 0-based rows. */
  readonly first: number;
  readonly last: number;
  /** `RowsBelowFilter.more`. */
  readonly more?: true;
  /** The 0-based rows of `RowsBelowFilter.unclear`, in order. */
  readonly unclear?: readonly number[];
  /** The rows held data, so the notice ends when they hold none. */
  readonly filled: boolean;
}

interface State {
  readonly steps: Steps | null;
  /** At most one for each sheet. */
  readonly below: readonly Below[];
  readonly added: Added | null;
}

/** What the notices keep of one history entry. */
interface Entry {
  readonly before: State;
  readonly after: State;
  /** The refusals before the entry. Steps with a higher `order` are newer than the entry. */
  readonly refusals: number;
  /** The ops of the entry that moved rows, columns, or the names in a formula. */
  readonly moves: readonly WorkbookOp[];
  /** The newer steps on each side of the entry, after an undo or a redo of it. */
  sides?: { readonly before: Steps; readonly after: Steps };
}

/** What the notices keep of one open workbook. */
interface Kept {
  state: State;
  /** The number of the refusals that gave steps. */
  refusals: number;
  /** The newest history entry after the last change: an undo takes this one. */
  newest: object | undefined;
  readonly entries: WeakMap<object, Entry>;
  /** The last notices, so that an equal one keeps its object. */
  shown: { steps: InsertSteps | null; below: RowsBelowFilter | null };
}

const NONE: State = { steps: null, below: [], added: null };
const keptOf = new WeakMap<WorkbookDocumentStore, Kept>();
const CODES: ReadonlySet<string> = new Set([
  'filter-record-chain',
  'filter-range-start',
  'filter-range-end',
]);

function kept(store: WorkbookDocumentStore): Kept {
  let known = keptOf.get(store);
  if (!known) {
    known = {
      state: NONE,
      refusals: 0,
      newest: historyDepth(store).newest,
      entries: new WeakMap(),
      shown: { steps: null, below: null },
    };
    keptOf.set(store, known);
  }
  return known;
}

const partOf = (pkg: XlsxPackage, sheet: string): string | undefined => {
  const index = workbookIndex(pkg);
  return index ? sheetByName(index, sheet)?.partName : undefined;
};

/** The formula of a cell as one text, `''` for a cell with only a value, or undefined when empty. */
function contentIn(el: Element | undefined): string | undefined {
  if (!el || !hasData(el)) return undefined;
  const f = child(el, 'x:f');
  return f ? `${attr(f, 'si') ?? ''}=${textOf(f)}` : '';
}

/** The element of a cell, or undefined when the sheet holds none. */
const cellAt = (pkg: XlsxPackage, partName: string, row: number, col: number) => {
  const part = xmlPartOf(pkg, partName);
  return part && sheetIndex(part).cells.get(cellKey(row, col))?.el;
};

type Place = Pick<NamedCell, 'partName' | 'row' | 'col'>;

/** The content of a cell in `pkg` (`contentIn`). */
const contentOf = (pkg: XlsxPackage, { partName, row, col }: Place) =>
  contentIn(cellAt(pkg, partName, row, col));

const samePlace = (a: Place, b: Place) =>
  a.partName === b.partName && a.row === b.row && a.col === b.col;

/**
 * Note an insert of rows that made no store change, and return whether it gives a notice to publish.
 * With no content at or below the new row, an accepted insert has nothing to move, so
 * `followFilterRows` does not see it. `from` is the revision before the insert.
 */
export function noteInsert(
  store: WorkbookDocumentStore,
  from: number,
  ops: readonly WorkbookOp[],
  result: TransactResult
): boolean {
  if (ops.length !== 1 || ops[0]!.op !== 'insertRows') return false;
  if (!result.ok) noteRefusedInsert(store, ops[0]!, result.rejection);
  else if (result.revision === from) {
    const known = kept(store);
    const old = known.state;
    known.state = stateAfter(old, store.package, store.package, ops);
    return known.state !== old;
  }
  return false;
}

/** Note a new record that `store` refused, with the cell or the defined name that it names. */
function noteRefusedInsert(
  store: WorkbookDocumentStore,
  op: Extract<WorkbookOp, { op: 'insertRows' }>,
  rejection: OpRejection
): void {
  const { code, about, belowFilter } = rejection;
  // Below the filter, the record goes to another place, and no step here leads there.
  if (!CODES.has(code) || belowFilter) return;
  const pkg = store.package;
  const partName = partOf(pkg, op.sheet);
  const known = kept(store);
  const old = known.state.steps;
  const same =
    old &&
    !old.notice.closed &&
    !old.inserted &&
    old.partName === partName &&
    old.at === op.start - 1;
  if (about?.kind === 'defined-name') {
    // The editor changes no defined name, so only steps that a cell started go on.
    const names = same ? definedNamesOf(pkg) : undefined;
    if (!same || !names) return;
    const steps = { ...old, order: (known.refusals += 1), refusal: refusalOf(rejection), names };
    known.state = { ...known.state, steps };
    return;
  }
  const cut = about?.name?.lastIndexOf('!') ?? -1;
  if (cut < 0 || (about!.kind !== 'cell' && about!.kind !== 'unclear-balance')) return;
  const cellPart = partOf(pkg, about!.name!.slice(0, cut));
  const at = parseCellRef(about!.name!.slice(cut + 1));
  if (!partName || !cellPart || !at) return;
  const own = { partName: cellPart, row: at.row, col: at.col };
  const formula = contentOf(pkg, own);
  if (formula === undefined) return;
  const others = (old?.cells ?? []).filter(
    (c) => !samePlace(c, own) && (same || contentOf(pkg, c) === undefined)
  );
  const chain = code === 'filter-record-chain' && about!.kind !== 'unclear-balance';
  const el = cellAt(pkg, own.partName, own.row, own.col);
  const { text, columns: needs } = neededColumns(
    pkg,
    about!,
    { name: op.sheet, partName },
    op.start - 1
  );
  const noted = plainFormula(el, text);
  const named = { ...own, formula, needs, ...(chain && { chain }) };
  const cells = [...others, { ...named, ...(noted !== undefined && { noted }) }];
  // Steps that keep a cell of the last ones continue them. A new refusal is news after a close.
  const goesOn = old && !old.notice.closed && (same || others.length > 0);
  const notice = goesOn ? old.notice : { closed: false };
  const refusal = refusalOf(rejection);
  const order = (known.refusals += 1);
  known.state = {
    ...known.state,
    steps: { notice, order, partName, at: op.start - 1, inserted: false, cells, refusal },
  };
}

/** The steps before an edit of rows, columns or sheet names: a cell that still refuses the row. */
const marked = (steps: Steps, before: XlsxPackage): Steps => ({
  ...steps,
  cells: steps.cells.map((c) => (contentOf(before, c) === c.formula ? { ...c, formula: null } : c)),
});

/** The steps after that edit: each such cell has the text that the edit gave its formula. */
function settled(steps: Steps | null, after: XlsxPackage): Steps | null {
  if (!steps?.cells.some((c) => c.formula === null)) return steps;
  const cells = steps.cells.flatMap((c) => {
    if (c.formula !== null) return [c];
    const { noted, ...rest } = c;
    const el = cellAt(after, c.partName, c.row, c.col);
    const formula = contentIn(el);
    if (formula === undefined) return [];
    const text = noted === undefined ? undefined : plainFormula(el, noted);
    return [{ ...rest, formula, ...(text !== undefined && { noted: text }) }];
  });
  return { ...steps, cells };
}

/** The formulas of a cell of the steps after a row or column edit of the sheet `partName`. */
function movedForms(
  cell: NamedCell,
  [partName, sheet]: readonly [string, string],
  edit: AxisEdit,
  before: XlsxPackage,
  isRecord: boolean,
  cleared: readonly NamedCell[]
): Pick<NamedCell, 'noted' | 'again' | 'unsure'> {
  const { noted, again } = cell;
  const host = workbookIndex(before)?.sheets.find((s) => s.partName === cell.partName)?.name;
  if (host === undefined) return {};
  if (isRecord) {
    // A cell of a third sheet counts as a formula, so nothing else is read.
    const isFormula = (name: string, row: number, col: number) => {
      const own = [sheet, host].find((n) => sheetNameKey(n) === sheetNameKey(name));
      if (own === undefined) return true;
      const place = { partName: own === sheet ? partName : cell.partName, row, col };
      // The user cleared it for this row, and it gets a formula again.
      if (cleared.some((c) => c.noted !== undefined && samePlace(c, place))) return true;
      return child(cellAt(before, place.partName, row, col), 'x:f') !== undefined;
    };
    const kindOf = (col: number) => {
      const list = countedList(before, partName);
      return list && totalColumn(list, col).kind;
    };
    const place = { row: cell.row, chain: !!cell.chain, kindOf };
    const forms = noted ? againForms(noted, host, sheet, edit, isFormula, place) : undefined;
    return {
      ...(forms && { again: forms }),
      ...(forms?.opening === undefined && { unsure: true as const }),
    };
  }
  const moved = (text: string) => movedText(text, host, sheet, edit);
  const next = noted === undefined ? undefined : moved(noted);
  // The column of the balance stays: a sheet with a filter refuses each edit of its columns.
  const forms = again && changedForms(again, moved);
  return { ...(next !== undefined && { noted: next }), ...(forms && { again: forms }) };
}

/**
 * The steps after a row or column edit of `sheet`, its part name and its name, in `before`. With
 * `record`, a new row of the list is the record that the steps wait for.
 */
function movedSteps(
  steps: Steps | null,
  sheet: readonly [string, string],
  edit: AxisEdit,
  before: XlsxPackage,
  record: boolean
): Steps | null {
  if (!steps) return null;
  const [partName] = sheet;
  // A row that goes in at another place can be the record too: the emptied cells still need it.
  const inList = steps.partName === partName && edit.axis === 'rows';
  const isRecord = record && inList && edit.kind === 'insert' && !steps.inserted;
  const cells = steps.cells.flatMap((c) => {
    const { noted: _noted, again: _again, ...rest } = c;
    return movedCell(
      { ...rest, ...movedForms(c, sheet, edit, before, isRecord, steps.cells) },
      partName,
      edit
    );
  });
  if (!inList) return { ...steps, cells };
  if (isRecord) return { ...steps, cells, at: edit.at, inserted: true };
  const at = movePosition(edit, steps.at);
  return at === null ? null : { ...steps, cells, at };
}

/**
 * The steps before the ops `moves`, which made `before` from `after`: an undo. Null when the cell
 * that refuses the row is not there. A cleared cell keeps no formula, because its text did not
 * move with the workbook.
 */
function movedBack(
  steps: Steps,
  moves: readonly WorkbookOp[],
  before: XlsxPackage,
  after: XlsxPackage
): Steps | null {
  let { at, cells } = marked(steps, before);
  cells = cells.map(withoutForms);
  for (const op of [...moves].reverse()) {
    const edit = axisEditOf(op);
    if (!edit) continue;
    const partName = partOf(after, edit.sheet);
    if (partName === undefined) return null;
    const back: AxisEdit = { ...edit, kind: edit.kind === 'insert' ? 'delete' : 'insert' };
    cells = cells.flatMap((c) => movedCell(c, partName, back));
    // The new record still goes to the place where a deleted row was.
    if (partName === steps.partName && edit.axis === 'rows') at = movePosition(back, at) ?? edit.at;
  }
  // Not a tail call: the work checks read this function from the call stack.
  const next = cells.at(-1)?.formula === null ? settled({ ...steps, at, cells }, after) : null;
  return next;
}

const belowOf = (list: readonly Below[], partName: string | undefined): Below | null =>
  list.find((b) => b.partName === partName) ?? null;

/** `list` with `next` in place of `own`. An equal list keeps its object. */
function withBelow(list: readonly Below[], own: Below | null, next: Below | null) {
  if (own === next) return list;
  const others = list.filter((b) => b !== own);
  return next ? [...others, next] : others;
}

/** Row numbers in order, and only those of the noticed rows. */
const unclearIn = (rows: Iterable<number>, first: number, last: number) => {
  const own = [...new Set(rows)].filter((r) => r >= first && r <= last);
  return own.length > 0 ? own.sort((a, b) => a - b) : undefined;
};

/** The unclear rows of `own` after a row edit. */
const movedUnclear = ({ unclear }: Below, edit: AxisEdit): Pick<Below, 'unclear'> =>
  unclear ? { unclear: unclear.flatMap((r) => movePosition(edit, r) ?? []) } : {};

/** The notice of `own` with one more row. That row is news, also after a close. */
const noticeOfMore = (own: Below | null): Notice =>
  own && !own.notice.closed ? own.notice : { closed: false };

/** The rows `own` below the filter `range` of a sheet after an insert or a delete of its rows. */
function movedBelow(
  own: Below | null,
  partName: string,
  range: TableRange | undefined,
  edit: AxisEdit
): Below | null {
  if (edit.axis !== 'rows' || !range) return own;
  const [header, , bottom] = range;
  if (own && (edit.kind === 'delete' || edit.at <= bottom)) {
    // An empty row says nothing more after a record went into the list, as the notice says.
    if (edit.kind === 'insert' && !own.filled) return null;
    const span = moveSpan(edit, own.first, own.last);
    return span && { ...own, ...movedUnclear(own, edit), first: span[0], last: span[1] };
  }
  if (edit.kind === 'delete') return own;
  if (own && edit.at >= own.first && edit.at <= own.last + 1)
    return {
      ...own,
      ...movedUnclear(own, edit),
      notice: noticeOfMore(own),
      last: own.last + edit.count,
    };
  if (edit.at !== bottom + 1 || bottom <= header) return own;
  const last = edit.at + edit.count - 1;
  return { notice: { closed: false }, partName, first: edit.at, last, filled: false };
}

/** Whether a row holds data in the columns of a range. */
function rowHolds(
  pkg: XlsxPackage,
  partName: string,
  rows: readonly [number, number],
  of: TableRange
) {
  const part = xmlPartOf(pkg, partName);
  for (const { byCol } of (part && rowsBetween(sheetIndex(part), rows[0], rows[1])) ?? [])
    if (byCol.some(({ col, el }) => col >= of[1] && col <= of[3] && hasData(el))) return true;
  return false;
}

/**
 * `own` with the entries directly below its rows in `pkg`, for a change that added or moved its
 * rows or wrote an amount in the last one. They are news, also after a close (`noticeOfMore`). A
 * closed notice that said to look further down stays closed. The change can also make a total of the
 * rows `changed`. A subtotal at the end leaves the notice, and null means that no row is left.
 */
function withEntriesBelow(
  own: Below,
  pkg: XlsxPackage,
  changed: ReadonlySet<number> | undefined
): Below | null {
  const part = xmlPartOf(pkg, own.partName);
  const range = part && listRange(part);
  const name = workbookIndex(pkg)?.sheets.find((s) => s.partName === own.partName)?.name;
  if (!range || name === undefined) return own;
  const sheet = filterSheet(pkg, part, name, range);
  const { more: _more, unclear: old = [], ...rest } = own;
  const checked = changed && checkRows(sheet, [own.first, own.last], changed);
  const end = checked?.last ?? own.last;
  if (end < own.first) return null;
  const kept = checked ? [...old.filter((r) => !changed.has(r)), ...checked.unclear] : old;
  const stays = own.more && own.notice.closed;
  const count = stays ? 0 : entriesBelow(sheet, end);
  const last = end + count;
  const unclear = unclearIn(
    count > 0 ? [...kept, ...(sheet.unclear ?? [])] : kept,
    own.first,
    last
  );
  const more = stays ? end === own.last : count === MAX_ENTRY_ROWS;
  const same = last === own.last && more === !!own.more;
  if (same && sameList(unclear ?? [], old)) return own;
  return {
    ...rest,
    last,
    ...(count > 0 && { notice: noticeOfMore(own) }),
    ...(more && { more }),
    ...(unclear && { unclear }),
  };
}

/**
 * The state after the ops of one change, which made `after` from `before`. `record` tells whether a
 * new row of the list is the record that the steps wait for.
 */
function stateAfter(
  state: State,
  before: XlsxPackage,
  after: XlsxPackage,
  ops: StoreChange['ops'],
  record = true
): State {
  let { steps, below } = state;
  let added = withoutSettled(state.added, ops, before);
  const cuts = steps !== null && movesFormula(ops);
  const unmarked = steps;
  if (steps && (cuts || ops.some(movesCells))) steps = marked(steps, before);
  /** The part name and the filter of each sheet name in the ops, before the change. */
  const sheets = new Map<string, readonly [string | undefined, FilterSheet | undefined]>();
  const sheetOf = (name: string) => {
    let known = sheets.get(name);
    if (!known) {
      const partName = partOf(before, name);
      const part = partName === undefined ? undefined : xmlPartOf(before, partName);
      const range = part && listRange(part);
      const filter = range && filterSheet(before, part, name, range);
      sheets.set(name, (known = [partName, filter]));
    }
    return known;
  };
  if (cuts) steps = followCut(unmarked!, steps!, ops, (name) => sheetOf(name)[0]);
  let moved = false;
  /** The sheets with an amount in the last row of their notice. */
  const lastRows = new Set<string>();
  /** The noticed rows of each sheet that can be a total after the change. */
  const changed = new Map<string, Set<number>>();
  const change = (partName: string, rows: Iterable<number>) => {
    const known = changed.get(partName) ?? new Set();
    changed.set(partName, known);
    for (const row of rows) known.add(row);
  };
  const marks = below.some((b) => b.unclear);
  for (const op of ops) {
    if (op.op === 'setCellValue') {
      // A row edit of the same change can move the filter, and then the insert gives the notice.
      if (moved) continue;
      const isAmount = op.value.type === 'number' || op.value.type === 'formula';
      if (!isAmount && !marks) continue;
      const [partName, filter] = sheetOf(op.sheet);
      const cell = partName !== undefined && filter ? parseCellRef(op.ref) : null;
      if (!partName || !filter || !cell) continue;
      const { range } = filter;
      const { row } = cell;
      const own = belowOf(below, partName);
      if (row <= range[2] || range[2] <= range[0]) continue;
      const noted = own && row >= own.first && row <= own.last;
      if (noted && (op.value.type === 'formula' || own.unclear?.includes(row)))
        change(partName, [row]);
      if (!isAmount) continue;
      // The last row can be an entry now, with more of them below it.
      if (noted && row === own.last) lastRows.add(partName);
      // An open notice names the row already. A closed one did not know its first amount.
      if (noted && !own.notice.closed) continue;
      const enters = entersAmount(filter, cell, op.value);
      if (!enters || (noted && enters !== 'first')) continue;
      const start = (own ? own.last : range[2]) + 1;
      // A subtotal is no entry, but the rows above it are.
      const last = enters === 'subtotal' ? row - 1 : row;
      if (!noted && (last < start || !joinsEntries(filter, start, row))) continue;
      const next = {
        partName,
        first: start,
        ...own,
        filled: true,
        notice: noticeOfMore(own),
        last: noted ? own.last : last,
      };
      // The same change can write the cells that an unclear formula reads, so it is read again.
      if (filter.unclear) change(partName, filter.unclear);
      below = withBelow(below, own, next);
    } else if (op.op === 'clearValues') {
      // An empty row is no total. The clear can have many cells, so read each unclear row again.
      const own = marks ? belowOf(below, sheetOf(op.sheet)[0]) : null;
      if (own?.unclear && !moved) change(own.partName, own.unclear);
    } else if (renames(op)) {
      const partName = sheetOf(op.sheet)[0];
      steps &&= afterSheetOp(steps, op, partName);
      // A new sheet of the same change can take the part name.
      if (op.op === 'deleteSheet') {
        below = below.filter((b) => b.partName !== partName);
        if (added?.partName === partName) added = null;
      }
    } else {
      const edit = axisEditOf(op);
      if (!edit) continue;
      const [partName, filter] = sheetOf(edit.sheet);
      if (partName === undefined) continue;
      moved = true;
      // The formulas of the steps are for one new record. Another one makes them wrong.
      const again = steps?.inserted && filter && editsRecord(edit, filter.range);
      steps = movedSteps(steps, [partName, edit.sheet], edit, before, record);
      if (steps && again) steps = { ...steps, cells: steps.cells.map(withoutForms) };
      added = movedAdded(added, partName, edit, filter?.range);
      const own = belowOf(below, partName);
      below = withBelow(below, own, movedBelow(own, partName, filter?.range, edit));
      const rows = edit.axis === 'rows' && changed.get(partName);
      if (rows)
        changed.set(partName, new Set([...rows].flatMap((r) => movePosition(edit, r) ?? [])));
    }
  }
  steps = settled(steps, after);
  for (const own of below) {
    const rows = changed.get(own.partName);
    if (!state.below.includes(own) || lastRows.has(own.partName) || rows)
      below = withBelow(below, own, withEntriesBelow(own, after, rows));
  }
  const same = steps === state.steps && below === state.below && added === state.added;
  return same ? state : { steps, below, added };
}

/** An undo: the package and the steps before it, and what the notices keep of its entry. */
interface Undone {
  readonly before: XlsxPackage;
  readonly steps: Steps | null;
  readonly entry: Entry | undefined;
}

/**
 * Whether an undo that leaves a named formula in place also put back what the user cleared for the
 * row. The refusal is no news then. An undo of another entry changes no cell of the steps.
 */
function leavesWork(steps: Steps, { before, steps: old, entry }: Undone, pkg: XlsxPackage) {
  // A cell from an earlier refusal is still empty.
  if (emptied(steps, pkg).length > 0) return false;
  if (!old) return true;
  // The cells of a moved sheet have other places in `before`. A deleted one is back.
  if (entry?.moves.length) return old.cells.length < steps.cells.length;
  // The entry can belong to earlier steps, whose cells say nothing about the newer refusal.
  const own = entry?.before.steps?.notice === steps.notice;
  return steps.cells.some((c, k) => {
    const isNamed = k === steps.cells.length - 1;
    if (!isNamed && !own) return false;
    const was = contentOf(before, c);
    return isNamed ? was !== c.formula : was === undefined;
  });
}

/** The part of a state that is still true in `pkg`. */
function current(state: State, pkg: XlsxPackage, undone: Undone | null): State {
  let { steps, below, added } = state;
  // An undo of a new sheet takes its cells away too, before another sheet gets its part name.
  if (steps?.cells.some((c) => !xmlPartOf(pkg, c.partName)))
    steps = { ...steps, cells: steps.cells.filter((c) => xmlPartOf(pkg, c.partName)) };
  if (steps) {
    const next = xmlPartOf(pkg, steps.partName) ? stepOf(steps, pkg) : null;
    if (!next && steps.inserted && !undone)
      added = withAnswers(added, steps.partName, steps.at, steps.cells, pkg);
    if (!next || (undone && next === 'change' && leavesWork(steps, undone, pkg))) steps = null;
  }
  for (const own of state.below) {
    const part = xmlPartOf(pkg, own.partName);
    const range = part && listRange(part);
    let next: Below | null = null;
    if (range && range[2] + 1 === own.first) {
      const holds = rowHolds(pkg, own.partName, [own.first, own.last], range);
      if (holds) next = own.filled ? own : { ...own, filled: true };
      else if (!own.filled && !own.notice.closed) next = own;
    }
    below = withBelow(below, own, next);
  }
  if (added && !xmlPartOf(pkg, added.partName)) added = null;
  const same = steps === state.steps && below === state.below && added === state.added;
  return same ? state : { steps, below, added };
}

/** The cells of the steps that are empty now. */
const emptied = (steps: Steps, pkg: XlsxPackage) =>
  steps.cells.filter((c) => xmlPartOf(pkg, c.partName) && contentOf(pkg, c) === undefined);

/**
 * Why the user cannot enter the last named formula again after a new row at `at`, or undefined: merged
 * cells cover its cell, or the row cannot take a value that it needs.
 */
function blockerOf(steps: Steps, pkg: XlsxPackage, at = steps.at): TargetBlocker | undefined {
  const named = steps.cells.at(-1);
  const host = named && xmlPartOf(pkg, named.partName)?.root;
  if (host && coversCell(host, named.row, named.col))
    return () => ({ unchangeable: 'merged-cell' });
  const root = xmlPartOf(pkg, steps.partName)?.root;
  if (!root || !named) return undefined;
  const why = named.needs && targetBlocker(root, at, named.needs);
  return why || notedBlocker(named, steps.partName, at, pkg);
}

/** The next step, or null when all are done. Closed steps go on only for a cell that is empty. */
function stepOf(steps: Steps, pkg: XlsxPackage): InsertSteps['step'] | null {
  const isOpen = (steps.inserted || steps.notice.closed) && emptied(steps, pkg).length > 0;
  if (steps.notice.closed && !isOpen) return null;
  // The noted text of a cell has wrong row numbers now, so that cell needs its formula too.
  if (steps.inserted) return isOpen || oldTextCells(steps.cells, pkg).length > 0 ? 'fill' : null;
  if (steps.names && sameNames(steps.names, pkg)) return 'change';
  const named = steps.cells.at(-1);
  if (!named) return 'insert';
  const content = contentOf(pkg, named);
  // The row cannot go in, so the empty cell needs its formula back.
  const stuck = content === undefined && blockerOf(steps, pkg) !== undefined;
  return content === named.formula || stuck ? 'change' : 'insert';
}

/**
 * The steps `now`, which are newer than `entry`, after an undo or a redo of that entry, or null when
 * their cell has no certain place. A cell that the entry cleared for its own steps needs its formula
 * again, so it joins the newer steps, also when the user closed its own. A formula
 * that the entry typed is gone after the undo, so the row can go in with nothing to enter again.
 */
function newerSteps(
  now: Steps,
  entry: Entry,
  undone: boolean,
  before: XlsxPackage,
  after: XlsxPackage
): Steps | null {
  const { sides, moves } = entry;
  // The way back gives the same steps as before.
  if (sides?.[undone ? 'after' : 'before'] === now) return sides[undone ? 'before' : 'after'];
  let next: Steps | null = now;
  if (moves.length > 0) {
    // The row that an entry of earlier steps adds is the record.
    const record = entry.before.steps !== null;
    next = undone
      ? movedBack(now, moves, before, after)
      : stateAfter({ ...NONE, steps: now }, before, after, moves, record).steps;
  }
  const own = (undone ? entry.before : entry.after).steps;
  if (!next) return null;
  const late = own?.inserted && { late: true as const };
  const empty = own ? emptied(own, after).map((c) => ({ ...c, ...late })) : [];
  const gone = undone
    ? emptied(next, after).filter((c) => !empty.some((e) => samePlace(e, c)))
    : [];
  if (empty.length === 0 && gone.length === 0) return next;
  const cells = next.cells
    .filter((c) => !gone.includes(c))
    .map((c) => empty.find((e) => samePlace(e, c)) ?? c);
  return { ...next, cells: [...empty.filter((e) => !cells.includes(e)), ...cells] };
}

/** Follow `change`, which made the package of `store` from `before`. */
export function followFilterRows(
  before: XlsxPackage,
  store: WorkbookDocumentStore,
  change: StoreChange
): void {
  const known = kept(store);
  const old = known.state;
  const pkg = store.package;
  const { newest } = historyDepth(store);
  const undone = change.origin === 'undo';
  const stepped = undone || change.origin === 'redo';
  const id = undone ? known.newest : newest;
  const entry = stepped && id ? known.entries.get(id) : undefined;
  let newer: Steps | null = null;
  if (!stepped) {
    const next = stateAfter(old, before, pkg, change.ops);
    const added = withChangedRows(next.added, before, pkg, change.ops);
    known.state = added === next.added ? next : { ...next, added };
  } else if (entry) {
    const past = undone ? entry.before : entry.after;
    const isNewer = old.steps && old.steps.order > entry.refusals;
    newer = isNewer ? newerSteps(old.steps, entry, undone, before, pkg) : null;
    // Closed steps do not show, but their empty cell still stops the next record.
    known.state = newer ? { ...past, steps: newer } : past;
  }
  const undo = undone ? { before, steps: old.steps, entry } : null;
  if (known.state !== NONE) known.state = current(known.state, pkg, undo);
  // The user left an empty row alone. A number typed into it later gives the notice again.
  const below = known.state.below.filter((b) => b.filled || !old.below.includes(b));
  if (below.length < known.state.below.length) known.state = { ...known.state, below };
  if (entry && newer && known.state.steps === newer)
    entry.sides = undone
      ? { before: newer, after: old.steps! }
      : { before: old.steps!, after: newer };
  if (!stepped && newest)
    known.entries.set(newest, {
      before: old,
      after: known.state,
      refusals: known.refusals,
      moves: (change.ops as readonly WorkbookOp[]).filter(movesCells),
    });
  known.newest = newest;
}

/**
 * The user closed the steps, or the notice of the rows on the shown sheet `partName`. No undo brings
 * it back. Returns whether there was one. Closed steps stay noted while a cell is empty, because the
 * next record would be left out of its formula.
 */
export function dismissFilterRows(
  store: WorkbookDocumentStore | undefined,
  notice: 'insertSteps' | 'rowsBelowFilter',
  partName: string | undefined
): boolean {
  const known = store && keptOf.get(store);
  if (!known) return false;
  const { steps, below, added } = known.state;
  const rows = notice === 'insertSteps' ? null : belowOf(below, partName);
  const open = steps && !steps.notice.closed ? steps : added;
  const own = notice === 'insertSteps' ? open : rows;
  if (!own || own.notice.closed) return false;
  own.notice.closed = true;
  // The next amount of a closed record is no news. An empty row can still become a record.
  if (rows && !rows.filled) known.state = { ...known.state, below: withBelow(below, rows, null) };
  return true;
}

/**
 * The steps with an empty cell, also after a close, for a row edit at the 0-based row `at` of `sheet`.
 * Null when no cell is empty or the sheet has no filter.
 */
export function waitingSteps(
  store: WorkbookDocumentStore,
  sheet: string,
  at: number
): Waiting | null {
  const steps = keptOf.get(store)?.state.steps;
  const pkg = store.package;
  const cells = steps ? emptied(steps, pkg) : [];
  if (!steps || cells.length === 0) return null;
  const sheets = workbookIndex(pkg)?.sheets ?? [];
  const entry = sheets.find((s) => sheetNameKey(s.name) === sheetNameKey(sheet));
  const part = xmlPartOf(pkg, entry?.partName);
  const range = part && listRange(part);
  if (!entry || !range) return null;
  const empty = cells.map((c) => ({
    name: `${sheets.find((s) => s.partName === c.partName)?.name}!${formatCellRef(c)}`,
    row: c.partName === entry.partName ? c.row : undefined,
  }));
  const { notice, refusal } = steps;
  const inserted = steps.inserted || cells.some((c) => c.late);
  const isOwnList = entry.partName === steps.partName;
  const isNamed = cells.at(-1) === steps.cells.at(-1);
  const why = !inserted && isOwnList && isNamed ? blockerOf(steps, pkg, at) : undefined;
  const about = refusal.about && { ...refusal.about, name: empty.at(-1)!.name };
  const blocked = why && { ...refusal, ...(about && { about }), ...why(entry.name) };
  return { inserted, isOwnList, range, empty, blocked, reopen: () => (notice.closed = false) };
}

/**
 * The notices for the snapshot. The steps show on each sheet, because they lead from one sheet to
 * another. The rows below a filter show on their own sheet, `partName`. An equal notice keeps its
 * object, so chrome does not render again.
 */
export function filterRowNotices(
  store: WorkbookDocumentStore | undefined,
  partName: string | undefined
): { readonly insertSteps: InsertSteps | null; readonly rowsBelowFilter: RowsBelowFilter | null } {
  const known = store && keptOf.get(store);
  if (!store || !known) return { insertSteps: null, rowsBelowFilter: null };
  const { shown, state } = known;
  const open = state.steps?.notice.closed ? null : state.steps;
  const steps = (open && shownSteps(open, store.package)) ?? shownCheck(state.added, store.package);
  const same = sameSteps(shown.steps, steps);
  if (!same) shown.steps = steps;
  const own = belowOf(state.below, partName);
  const here = own?.notice.closed ? null : own;
  const below = here && shownBelow(here, store.package);
  const was = shown.below;
  if (!(
    below &&
    was?.first === below.first &&
    was.last === below.last &&
    was.more === below.more &&
    sameList(was.unclear ?? [], below.unclear ?? []) &&
    was.range === below.range
  ))
    shown.below = below;
  return { insertSteps: shown.steps, rowsBelowFilter: shown.below };
}

function shownSteps(steps: Steps, pkg: XlsxPackage): InsertSteps | null {
  const sheets = workbookIndex(pkg)?.sheets ?? [];
  const nameOf = (partName: string) => sheets.find((s) => s.partName === partName)?.name;
  const sheet = nameOf(steps.partName);
  const step = stepOf(steps, pkg);
  if (sheet === undefined || !step) return null;
  const byName = step === 'change' && !!steps.names && sameNames(steps.names, pkg);
  const empty = () => emptied(steps, pkg);
  const named = byName ? [] : step === 'change' ? steps.cells.slice(-1) : empty();
  const cells = refsOf(named, nameOf);
  const { about } = steps.refusal;
  const last = steps.cells.at(-1);
  const host = last && !byName ? nameOf(last.partName) : undefined;
  // The refusal names the cell at its place of that time.
  const name = host === undefined ? about?.name : `${host}!${formatCellRef(last!)}`;
  const refusal =
    about && name !== about.name ? { ...steps.refusal, about: { ...about, name } } : steps.refusal;
  const place = { step, sheet, row: steps.at + 1, cells };
  const unchangeable = step === 'change' ? unchangeableOf(pkg, refusal.about) : undefined;
  const blocker = step === 'change' && !byName ? blockerOf(steps, pkg) : undefined;
  const why = unchangeable ? { unchangeable } : blocker && blocker(sheet);
  if (why) {
    const restore = refsOf(empty(), nameOf);
    const said = { ...refusal, ...why };
    return { ...place, refusal: said, ...(restore.length > 0 && { restore }) };
  }
  const sum =
    step === 'change' && host !== undefined && notedHeaderTotal(steps, refusal, host, pkg);
  const shown = { ...place, refusal: sum ? { ...refusal, headerTotal: sum } : refusal };
  if (step !== 'fill') return shown;
  const old = oldTextCells(steps.cells, pkg);
  const waiting = steps.cells.filter((c) => named.includes(c) || old.includes(c));
  const next = nextCells(waiting, steps.partName, steps.at, pkg);
  const { cells: now, later, totals, forms, groups = [] } = next;
  const list = totals && countedList(pkg, steps.partName);
  /** The balance of the new row that a formula links to, while it is empty. */
  const balanceOf = (col: number) => {
    const own = { partName: steps.partName, row: steps.at, col };
    return contentOf(pkg, own) === undefined ? `${sheet}!${formatCellRef(own)}` : undefined;
  };
  const own = now.map((c) => {
    const again = forms ?? c.again;
    if (!again) return c;
    return { ...c, again: { ...again, ...(groups.includes(c) && { group: true as const }) } };
  });
  const oldNow = now.filter((c) => old.includes(c));
  return {
    ...shown,
    cells: refsOf(now, nameOf),
    ...(later.length > 0 && { later: refsOf(later, nameOf) }),
    ...(oldNow.length > 0 && { old: refsOf(oldNow, nameOf) }),
    ...(list && { totals: shownTotals(list, steps.at, totals) }),
    ...shownFormulas(own, (c) => refsOf([c], nameOf)[0]!, balanceOf),
  };
}

function shownBelow(own: Below, pkg: XlsxPackage): RowsBelowFilter | null {
  const { partName, first, last, more, unclear } = own;
  const part = xmlPartOf(pkg, partName);
  const range = part && listRange(part);
  if (!range) return null;
  const [top, left, bottom, right] = range;
  const start = formatCellRef({ row: top, col: left });
  const end = formatCellRef({ row: bottom, col: right });
  return {
    first: first + 1,
    last: last + 1,
    range: `${start}:${end}`,
    ...(more && { more }),
    ...(unclear?.length && { unclear: unclear.map((r) => r + 1) }),
  };
}
