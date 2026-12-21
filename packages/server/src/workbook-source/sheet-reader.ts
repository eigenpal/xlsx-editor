/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The `CellSource` of a snapshot (server task 2.2; design D1 of the change `workbook-formulas`):
// the cells, sheets, and names of one pinned store revision, read with the store and `cellValue`
// of core. Formerly the test source `formula-engine/__tests__/package-source.ts`. It gives the
// stored values as the file holds them; `proven-source.ts` decides which of them a run may read.
//
// - A value cell (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) gives its `cellValue`. A date
//   cell (`@t="d"`) gives `unknown`: this source does no calendar arithmetic, and design D1
//   allows `unknown` for a date. An error value outside 18.17.3, and a value that core cannot
//   read, give `unknown`.
// - A value with no single meaning is `unknown` (`valueOpaque` of `snapshot.ts`): value content
//   of a cell in a markup-compatibility wrapper (Part 3, 7.5; `holdsWrappedValue` of core), a
//   string item that hides text (`CT_Rst`, 18.4.8; `stringItemHidesText`), and a shared string
//   index while the order of the items (`CT_Sst`, 18.4.9; `sharedStringOrder`) is not proven. The
//   `stored` value of such a formula cell is null.
// - A formula cell gives the text of its `x:f` (`CT_CellFormula`, 18.3.1.40), a direct child or
//   the first `x:f` of a markup-compatibility branch (`wrappedFormula` of core, as the display
//   shows it; `proven-source.ts` blocks a cell whose branches disagree), and its `x:f/@t`
//   (`ST_CellFormulaType`, 18.18.6). A shared formula child ignores its own text: 18.3.1.40 makes
//   the master formula of its group (`@si`, an `xsd:unsignedInt`) override it, moved by the
//   offset of the child. `stored` is its cached `x:v` (`ST_Xstring`, 18.3.1.96), direct or of the
//   branch of a wrapped formula (`wrappedValue`), or null when it has none. An `x:is` is no
//   cached value, and a stored value that the engine cannot read is null too.
// - Each cell inside the `@ref` (`ST_Ref`, 18.18.62) of an array formula or a data table, other
//   than the cell of its `x:f`, is `unknown`, with or without an `x:c`. A cell reference of an
//   `@ref` reads without case, with `$`, and with leading zeros in its row. The ranges of a sheet
//   are in a bounded index (`blocksOf`, `box-index.ts`), so a check costs the ranges near the
//   cell. A sheet with more than `MAX_SHEET_BOXES` ranges, or a bad `@ref`, is unavailable.
// - A worksheet that this source cannot read with one meaning is unavailable: by key, its cells
//   are `unknown`, and its formulas are not available. These are a worksheet with no single
//   `x:sheetData` (`CT_Worksheet`, 18.3.1.99), a problem of the sheet index of core (a duplicate
//   cell, rows out of order), an `x:f/@t` outside `ST_CellFormulaType`, an
//   `x:f` in a cell of `@t="inlineStr"` (18.3.1.4 allows only `x:is` there), a shared group with
//   no master, two masters, or a child outside the `@ref` of its master, and an array formula or
//   data table with no `@ref` that names a range. A sheet whose part is not a worksheet is
//   unavailable too. Two sheets of one key (`sheetNameKey`) are unavailable by key. The sheet ids
//   are the ids of the snapshot.
// - Defined names (`x:definedName`, `CT_DefinedName`, 18.2.5) by scope and key; `@localSheetId`
//   is an `xsd:unsignedInt`. A table name is `x:table/@displayName` (`CT_Table`, 18.5.1.2;
//   `ST_Xstring`) of a Table Definition part (12.3.21): the target of a worksheet relationship of
//   the table type, with the table content type and an `x:table` root. It is in the workbook
//   scope. Two names of one key are `ambiguous`.
// - A shared child gets the formula of its master moved to it on first read, once for each
//   snapshot (`formulaAt`). A formula that cannot move, such as a reference moved off the grid,
//   makes that child `unknown`.
// - A defined name in a markup-compatibility branch (Part 3, 7.5 and 9.3) makes its key
//   `ambiguous` in every scope; a wrapped or repeated `x:definedNames` makes every name so. Name
//   records are frozen.
// - Text with an element child has no single value: a reader removes an ignorable element,
//   unwraps a ProcessContent one, or takes one branch of an `mc:AlternateContent` (Part 3, 7.2,
//   7.3 and 9.2 to 9.4), so the joined text of the descendants is never read. Such an `x:v` makes
//   its cell `unknown` (`valueOpaque`), such an `x:f` makes its cell and, for a shared master,
//   each child `unknown`, and such an `x:definedName` makes its key `ambiguous` in every scope.
// - An array formula or data table master in an element of another namespace adds its range too,
//   even when core reads no formula in its cell: a ProcessContent pair (Part 3, 7.3) can unwrap it.
// - One source is made for each snapshot: each sheet is read on first use, and its sorted keys,
//   ranges, and moved formulas are kept by the snapshot.
import {
  MAX_COLS,
  MAX_ROWS,
  NS,
  TABLE_REL,
  attr,
  binaryPartOf,
  cellHasFormula,
  cellKey,
  child,
  children,
  columnNumber,
  contentTypeOf,
  decodeXml,
  decodeXstring,
  holdsWrappedValue,
  moveFormula,
  parseXmlPart,
  relationshipsOf,
  sheetNameKey,
  tableContentTypeTest,
  wrappedFormula,
  wrappedFormulas,
  wrappedValue,
  xmlPartOf,
  type Element,
  type SheetIndex,
} from '@xlsx-editor.dev/core/store';
import { cellValue } from '@xlsx-editor.dev/core/cascade';
import { isFormulaError, type CalculatedValue } from '../formula/formula-values';
import type {
  CellArea,
  CellSource,
  FormulaCell,
  FormulaType,
  NameInput,
  SheetId,
  SheetLookup,
  SourceCell,
} from '../formula-engine/source';
import {
  markupCandidates,
  plainText,
  sheetIndexOf,
  valueOpaque,
  snapshotState,
  consumeSteps,
  onceReady,
  keySteps,
  type SnapshotState,
  type WorkbookSnapshot,
} from './snapshot';
import { MAX_SHEET_BOXES, boxIndex, type Block, type BoxIndex } from './box-index';

const FORMULA_TYPES: ReadonlySet<string> = new Set(['normal', 'shared', 'array', 'dataTable']);

/** A shared formula child before its master formula is moved to it. */
interface PendingChild {
  readonly text: string;
  readonly rows: number;
  readonly cols: number;
  readonly stored: CalculatedValue | null;
}

/** A formula cell as this source reads it. */
interface FormulaRead {
  readonly text: string;
  readonly type: FormulaType;
  readonly stored: CalculatedValue | null;
}

interface SheetData {
  readonly id: SheetId;
  /** A worksheet that this source reads with one meaning. */
  readonly available: boolean;
  readonly index: SheetIndex | undefined;
  /** The cell keys in ascending order: row by row. */
  readonly keys: readonly number[];
  /** The array formula and data table ranges, indexed; undefined on an unavailable sheet. */
  readonly blocks: BoxIndex<Block> | undefined;
  /** Each formula cell by key; a shared child gets its entry on first read (`formulaAt`). */
  readonly formulas: Map<number, FormulaRead | null>;
  /** The shared children whose formula is not moved yet, by key. */
  readonly pending: Map<number, PendingChild>;
  /** The key of the master of each shared formula child, by the key of the child. */
  readonly masters: ReadonlyMap<number, number>;
}

// Values that a reader shares are frozen, so no reader can change what a later read sees.
const UNKNOWN: SourceCell = Object.freeze({ kind: 'unknown' });
const AMBIGUOUS_NAME: NameInput = Object.freeze({ kind: 'ambiguous' });
const EMPTY: SourceCell = Object.freeze({ kind: 'empty' });

const rowOf = (key: number): number => Math.floor(key / MAX_COLS);

/** The first index of a sorted list whose value is at least `value`. */
function lowerBound(list: readonly number[], value: number): number {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (list[mid]! < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** An `xsd:unsignedInt` of ASCII digits, leading zeros included, or undefined. */
function unsignedInt(raw: string | undefined): number | undefined {
  if (raw === undefined || raw.length === 0) return undefined;
  let value = 0;
  for (let i = 0; i < raw.length; i += 1) {
    const c = raw.charCodeAt(i);
    if (c < 48 || c > 57) return undefined;
    value = value * 10 + (c - 48);
    if (value > 0xffffffff) return undefined;
  }
  return value;
}

const isLetter = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);

/**
 * One end of an `@ref`: column letters, a row, or both, each with an optional `$`, letters
 * without case and a row with leading zeros (18.17.2.3.1).
 */
function refEnd(text: string): { row?: number; col?: number } | undefined {
  let i = text.charCodeAt(0) === 36 ? 1 : 0;
  const lettersStart = i;
  while (i < text.length && isLetter(text.charCodeAt(i))) i += 1;
  const letters = text.slice(lettersStart, i);
  if (letters.length > 3) return undefined;
  // A `$` before the row; a `$` before a row with no letters (`$1`) was read as the first one.
  if (letters.length > 0 && text.charCodeAt(i) === 36) {
    i += 1;
    if (i === text.length) return undefined;
  }
  const digits = text.slice(i);
  const row = digits.length > 0 ? unsignedInt(digits) : undefined;
  if (digits.length > 0 && (row === undefined || row < 1 || row > MAX_ROWS)) return undefined;
  const col = letters.length > 0 ? columnNumber(letters.toUpperCase()) : undefined;
  if (col !== undefined && !(col >= 1 && col <= MAX_COLS)) return undefined;
  if (row === undefined && col === undefined) return undefined;
  return {
    ...(row !== undefined ? { row: row - 1 } : {}),
    ...(col !== undefined ? { col: col - 1 } : {}),
  };
}

/**
 * The area of an `@ref` (`ST_Ref`, 18.18.62): one cell, two cells, whole columns (`A:B`), or
 * whole rows (`1:2`); undefined when it names none.
 */
function refArea(ref: string | undefined): CellArea | undefined {
  if (ref === undefined) return undefined;
  const parts = ref.split(':');
  if (parts.length > 2) return undefined;
  const from = refEnd(parts[0]!);
  const to = refEnd(parts[1] ?? parts[0]!);
  if (!from || !to) return undefined;
  const cells = from.row !== undefined && from.col !== undefined;
  if (cells !== (to.row !== undefined && to.col !== undefined)) return undefined;
  if (!cells) {
    // Whole columns or whole rows: both ends of one kind, and only with `:`.
    if (parts.length !== 2) return undefined;
    if (
      from.col !== undefined &&
      to.col !== undefined &&
      from.row === undefined &&
      to.row === undefined
    )
      return {
        top: 0,
        bottom: MAX_ROWS - 1,
        left: Math.min(from.col, to.col),
        right: Math.max(from.col, to.col),
      };
    if (
      from.row !== undefined &&
      to.row !== undefined &&
      from.col === undefined &&
      to.col === undefined
    )
      return {
        top: Math.min(from.row, to.row),
        bottom: Math.max(from.row, to.row),
        left: 0,
        right: MAX_COLS - 1,
      };
    return undefined;
  }
  return {
    top: Math.min(from.row!, to.row!),
    left: Math.min(from.col!, to.col!),
    bottom: Math.max(from.row!, to.row!),
    right: Math.max(from.col!, to.col!),
  };
}

/** A value of `cellValue` as a calculated value, or undefined when the engine cannot read it. */
function readValue(
  value: ReturnType<typeof cellValue>['value']
): CalculatedValue | 'empty' | undefined {
  switch (value.kind) {
    case 'empty':
      return 'empty';
    case 'number':
      return { kind: 'number', value: value.value };
    case 'string':
      return { kind: 'string', text: value.text };
    case 'boolean':
      return { kind: 'boolean', value: value.value };
    case 'error':
      return isFormulaError(value.code) ? { kind: 'error', code: value.code } : undefined;
    case 'date':
      return undefined;
  }
}

/**
 * The array formula and data table ranges of a sheet part, indexed once for each snapshot: the
 * `@ref` of the `x:f` that core reads when its `@t` is `array` or `dataTable`, and the `@ref` of
 * each such master in a wrapper branch (`wrappedFormulas`), once for each master and range. A
 * master in an element of another namespace counts too, also when core sees no formula in the
 * cell: a ProcessContent name pair (ECMA-376 Part 3, 7.3) makes a reader unwrap the element
 * (9.2 and 9.4), so its range can hold output. Null when a master names no range, or when the
 * sheet has more ranges than an index takes.
 */
export function blocksOf(
  state: SnapshotState,
  ordinal: number,
  index: SheetIndex
): BoxIndex<Block> | null {
  const kept = state.blocks.get(ordinal);
  if (kept !== undefined) return kept;
  return consumeSteps(blockSteps(state, ordinal, index));
}

function* blockSteps(
  state: SnapshotState,
  ordinal: number,
  index: SheetIndex
): Generator<undefined, BoxIndex<Block> | null> {
  const kept = state.blocks.get(ordinal);
  if (kept !== undefined) return kept;
  return yield* onceReady(state.blocks, ordinal, makeBlocks(state, ordinal, index));
}

function* makeBlocks(state: SnapshotState, ordinal: number, index: SheetIndex) {
  const blocks = yield* blockList(state, ordinal, index);
  return (blocks && boxIndex(blocks, state.blockVisits)) ?? null;
}

/** The ranges of `blocksOf`, or undefined for a master with no range or too many ranges. */
function* blockList(
  state: SnapshotState,
  ordinal: number,
  index: SheetIndex
): Generator<undefined, Block[] | undefined> {
  const blocks: Block[] = [];
  // One range for each master and box: the branches of a wrapped master repeat its range.
  const seen = new Set<string>();
  for (const key of yield* keySteps(state, ordinal, index)) {
    yield undefined;
    const entry = index.cells.get(key)!;
    const formula = cellHasFormula(entry.el);
    // Value content in an element outside SpreadsheetML (`holdsWrappedValue` of core, read once
    // per cell): only such a cell is walked for an `x:f` there, nested ones included.
    const wrapped = holdsWrappedValue(entry.el);
    if (!formula && !wrapped) continue;
    const direct = child(entry.el, 'x:f');
    const masters: Element[] = direct ? [direct] : [];
    if (formula) masters.push(...wrappedFormulas(entry.el));
    if (wrapped) masters.push(...markupCandidates(entry.el, 'f'));
    for (const f of masters) {
      const t = attr(f, 't');
      if (t !== 'array' && t !== 'dataTable') continue;
      const area = refArea(attr(f, 'ref'));
      if (!area) return undefined;
      const id = `${entry.row}:${entry.col}:${area.top}:${area.left}:${area.bottom}:${area.right}`;
      if (seen.has(id)) continue;
      if (blocks.length >= MAX_SHEET_BOXES) return undefined;
      seen.add(id);
      blocks.push({ ...area, row: entry.row, col: entry.col });
    }
  }
  return blocks;
}

/**
 * The formula of a cell, or undefined for none. A shared child gets the formula of its master,
 * moved by its offset (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40), once for each snapshot; the
 * code units moved count in the work of the snapshot. A text that cannot be moved, such as a
 * reference moved off the grid, gives null: the cell is unknown. Each move reads at most one
 * formula text, which the tokenizer bounds (`MAX_FORMULA_LENGTH` of core) before it reads it.
 */
function formulaAt(
  state: SnapshotState,
  data: SheetData,
  key: number
): FormulaRead | null | undefined {
  const known = data.formulas.get(key);
  if (known !== undefined) return known;
  const child = data.pending.get(key);
  if (!child) return undefined;
  state.work.translations += 1;
  state.work.translatedUnits += child.text.length;
  const moved = moveFormula(child.text, { rows: child.rows, cols: child.cols });
  const read = moved.ok
    ? Object.freeze({ text: moved.text, type: 'shared' as const, stored: child.stored })
    : null;
  data.formulas.set(key, read);
  data.pending.delete(key);
  return read;
}

/** The sheet of a worksheet part: its cells, ranges, and formulas, or unavailable. */
function* sheetData(
  state: SnapshotState,
  ordinal: number,
  worksheet: boolean
): Generator<undefined, SheetData> {
  yield undefined;
  const { pkg, book } = state;
  const id = state.ids[ordinal]!;
  const index = sheetIndexOf(state, ordinal);
  const keys = index ? yield* keySteps(state, ordinal, index) : [];
  const formulas = new Map<number, FormulaRead | null>();
  const pending = new Map<number, PendingChild>();
  const masterKeys = new Map<number, number>();
  const unavailable = (): SheetData => ({
    id,
    available: false,
    index,
    keys,
    blocks: undefined,
    formulas,
    pending,
    masters: new Map(),
  });
  if (!worksheet || !index || index.problems.length > 0) return unavailable();

  // The text of a master is undefined when its `x:f` has an element child (`plainText`).
  const masters = new Map<
    number,
    { row: number; col: number; text: string | undefined; area: CellArea }
  >();
  const sharedChildren: { key: number; row: number; col: number; si: number }[] = [];
  const read = new Map<number, { f: Element; type: FormulaType; el: Element }>();
  for (const key of keys) {
    yield undefined;
    const entry = index.cells.get(key)!;
    if (!cellHasFormula(entry.el)) continue;
    if (attr(entry.el, 't') === 'inlineStr') return unavailable();
    const f = child(entry.el, 'x:f') ?? wrappedFormula(entry.el);
    const t = attr(f, 't') ?? 'normal';
    if (!f || !FORMULA_TYPES.has(t)) return unavailable();
    const type = t as FormulaType;
    read.set(key, { f, type, el: entry.el });
    if (type === 'shared') {
      const si = unsignedInt(attr(f, 'si'));
      if (si === undefined) return unavailable();
      if (attr(f, 'ref') !== undefined) {
        const area = refArea(attr(f, 'ref'));
        const plain = plainText(f);
        const text = plain === undefined ? undefined : decodeXstring(plain);
        if (!area || masters.has(si) || text?.length === 0) return unavailable();
        masters.set(si, { row: entry.row, col: entry.col, text, area });
      } else sharedChildren.push({ key, row: entry.row, col: entry.col, si });
    }
  }
  const moves = new Map<number, { text: string; rows: number; cols: number }>();
  // The shared children whose master text has no single value: each one is unknown.
  const uncertain = new Set<number>();
  for (const c of sharedChildren) {
    yield undefined;
    const master = masters.get(c.si);
    const inside =
      master !== undefined &&
      c.row >= master.area.top &&
      c.row <= master.area.bottom &&
      c.col >= master.area.left &&
      c.col <= master.area.right;
    if (!master || !inside) return unavailable();
    // The master formula is moved to the child on first read only (`formulaAt`), so a run that
    // stops at its budget, or a read of another cell, moves no other formula.
    if (master.text === undefined) uncertain.add(c.key);
    else
      moves.set(c.key, { text: master.text, rows: c.row - master.row, cols: c.col - master.col });
    masterKeys.set(c.key, cellKey(master.row, master.col));
  }
  for (const [key, { f, type, el }] of read) {
    yield undefined;
    const direct = child(el, 'x:f') !== undefined;
    const cached = child(el, 'x:v') ?? (direct ? undefined : wrappedValue(el));
    const stored =
      cached && !valueOpaque(state, el)
        ? readValue(cellValue(pkg, book, el, false).value)
        : undefined;
    const kept = stored && stored !== 'empty' ? Object.freeze(stored) : null;
    const move = moves.get(key);
    // A formula whose `x:f` has an element child, or a shared child of such a master, has no
    // single text (ECMA-376 Part 3, 9.2 to 9.4): the cell is unknown, never the joined text.
    const plain = move || uncertain.has(key) ? undefined : plainText(f);
    if (move) pending.set(key, { ...move, stored: kept });
    else if (plain === undefined) formulas.set(key, null);
    else formulas.set(key, Object.freeze({ text: decodeXstring(plain), type, stored: kept }));
  }
  // A master with no range, or more ranges than an index takes: the sheet is unavailable, never
  // scanned for each read.
  const indexed = yield* blockSteps(state, ordinal, index);
  if (!indexed) return unavailable();
  return {
    id,
    available: true,
    index,
    keys,
    blocks: indexed,
    formulas,
    pending,
    masters: masterKeys,
  };
}

/** A `CellSource` over a snapshot, or undefined for an object that no capture made. */
export function snapshotCellSource(snapshot: WorkbookSnapshot): CellSource | undefined {
  const found = snapshotState(snapshot);
  if (!found) return undefined;
  // One source for each snapshot: its sheets, names, and moved formulas are read once.
  const made = sources.get(found);
  if (made) return made;
  const state: SnapshotState = found;
  const { pkg, book, ids } = state;
  const sheetNames = snapshot.sheets.map((sheet) => sheet.name);
  const idOf = (entry: (typeof book.sheets)[number]): SheetId => ids[entry.index]!;
  // Each sheet is read once, on first use.
  const read = new Map<number, SheetData>();
  function* prepare(ordinal: number): Generator<undefined, SheetData> {
    const found = read.get(ordinal);
    if (found) return found;
    return yield* onceReady(
      read,
      ordinal,
      sheetData(state, ordinal, book.sheets[ordinal]!.kind === 'worksheet')
    );
  }
  const dataAt = (ordinal: number): SheetData =>
    read.get(ordinal) ?? consumeSteps(prepare(ordinal));
  const ordinals = new Map<SheetId, number>(ids.map((id, i) => [id, i]));
  const byId = (id: SheetId): SheetData | undefined => {
    const ordinal = ordinals.get(id);
    return ordinal === undefined ? undefined : dataAt(ordinal);
  };
  // A prefix resolves to one sheet. Two sheets of one key are unavailable in either sheet order.
  const byKey = new Map<string, number | null>();
  for (const [i, name] of sheetNames.entries()) {
    const key = sheetNameKey(name);
    byKey.set(key, byKey.has(key) ? null : i);
  }

  const blockAt = (data: SheetData, row: number, col: number): boolean =>
    data.blocks?.at(row, col, (b) => !(row === b.row && col === b.col)) !== undefined;

  function cell(id: SheetId, row: number, col: number): SourceCell {
    const data = byId(id);
    if (!data?.available || !data.index) return UNKNOWN;
    if (blockAt(data, row, col)) return UNKNOWN;
    const key = cellKey(row, col);
    const formula = formulaAt(state, data, key);
    if (formula === null) return UNKNOWN;
    if (formula) return Object.freeze({ kind: 'formula', ...formula });
    const entry = data.index.cells.get(key);
    if (!entry) return EMPTY;
    // A value with no single meaning (wrapped content, hidden string text, an unproven shared
    // string order) is unknown, never empty or another item.
    if (valueOpaque(state, entry.el)) return UNKNOWN;
    const resolved = cellValue(pkg, book, entry.el, false);
    if (resolved.problem) return UNKNOWN;
    const value = readValue(resolved.value);
    return value === undefined ? UNKNOWN : value === 'empty' ? EMPTY : Object.freeze(value);
  }

  /**
   * The positions of an area in sheet order: each existing cell, and each position of a block
   * range. Lazy: a reader that stops at its first `unknown` reads no further position.
   */
  function* cells(id: SheetId, area: CellArea) {
    const data = byId(id);
    if (!data?.available) {
      // An unavailable sheet gives its first position as unknown, and a reader stops there.
      if (data) yield { row: area.top, col: area.left, input: UNKNOWN };
      return;
    }
    const keys = data.keys;
    // The ranges that meet the area, by first row. `active` holds the ranges of the current row,
    // so a row costs its own ranges, never every range of the area. Each range examined counts
    // in the block visits of the snapshot.
    const starts = [...(data.blocks?.meeting(area) ?? [])].sort((a, b) => a.top - b.top);
    let started = 0;
    let active: Block[] = [];
    let i = lowerBound(keys, cellKey(area.top, area.left));
    let row = area.top;
    while (row <= area.bottom) {
      // The next key inside the columns of the area, found by search, never by a scan of a row.
      let keyRow = Infinity;
      while (i < keys.length) {
        const r = rowOf(keys[i]!);
        const c = keys[i]! % MAX_COLS;
        if (r > area.bottom) break;
        if (c < area.left) i = lowerBound(keys, cellKey(r, area.left));
        else if (c > area.right) i = lowerBound(keys, cellKey(r + 1, area.left));
        else {
          keyRow = r;
          break;
        }
      }
      state.blockVisits.visits += active.length;
      active = active.filter((b) => b.bottom >= row);
      const blockRow =
        active.length > 0
          ? row
          : started < starts.length
            ? Math.max(starts[started]!.top, row)
            : Infinity;
      row = Math.min(keyRow, blockRow);
      if (row > area.bottom) return;
      state.blockVisits.visits += active.length;
      active = active.filter((b) => b.bottom >= row);
      while (started < starts.length && starts[started]!.top <= row) {
        state.blockVisits.visits += 1;
        if (starts[started]!.bottom >= row) active.push(starts[started]!);
        started += 1;
      }
      const cols: number[] = [];
      while (i < keys.length && rowOf(keys[i]!) === row) {
        const col = keys[i]! % MAX_COLS;
        if (col > area.right) break;
        cols.push(col);
        i += 1;
      }
      const spans = active.map(
        (b) => [Math.max(b.left, area.left), Math.min(b.right, area.right)] as const
      );
      let k = 0;
      let col = area.left;
      for (;;) {
        while (k < cols.length && cols[k]! < col) k += 1;
        let next = k < cols.length ? cols[k]! : Infinity;
        state.blockVisits.visits += spans.length;
        for (const [l, r] of spans) if (r >= col) next = Math.min(next, Math.max(l, col));
        if (next > area.right) break;
        // The range reader must reserve its step before the source resolves the value.
        const currentRow = row;
        yield {
          row: currentRow,
          col: next,
          get input() {
            return cell(id, currentRow, next);
          },
        };
        col = next + 1;
      }
      row += 1;
    }
  }

  const names = new Map<SheetId | null, Map<string, NameInput>>();
  const addName = (scope: SheetId | null, name: string, input: NameInput) => {
    let scoped = names.get(scope);
    if (!scoped) names.set(scope, (scoped = new Map()));
    const key = sheetNameKey(name);
    scoped.set(key, scoped.has(key) ? AMBIGUOUS_NAME : Object.freeze(input));
  };
  const workbookRoot = xmlPartOf(pkg, book.mainPart)?.root;
  // A defined name in a markup-compatibility branch (ECMA-376 Part 3, 7.5 and 9.3) can hide or
  // replace another of its key, local or workbook: each such key is ambiguous in every scope. A
  // wrapped `x:definedNames`, two of them, or a wrapped name with no `@name` make every name so.
  const lists = markupCandidates(workbookRoot, 'definedNames');
  const list =
    lists.length === 1 && workbookRoot?.children.includes(lists[0]!) ? lists[0] : undefined;
  const uncertain = new Set<string>();
  let allUncertain = lists.length > 0 && !list;
  if (list) {
    const direct = new Set(children(list, 'x:definedName'));
    for (const el of markupCandidates(list, 'definedName')) {
      if (direct.has(el)) continue;
      const raw = attr(el, 'name');
      if (raw) uncertain.add(sheetNameKey(decodeXstring(raw)));
      else allUncertain = true;
    }
  }
  for (const el of children(list, 'x:definedName')) {
    // The name and the text of a defined name are `ST_Xstring` (`CT_DefinedName`, 18.2.5).
    const raw = attr(el, 'name');
    if (!raw) continue;
    const name = decodeXstring(raw);
    const local = attr(el, 'localSheetId');
    const position = unsignedInt(local);
    if (local !== undefined && (position === undefined || book.sheets[position] === undefined))
      continue;
    // A name text with an element child has no single value (`plainText`; Part 3, 9.2 to 9.4):
    // its key is ambiguous in every scope, as for a wrapped name.
    const text = plainText(el);
    if (text === undefined) {
      uncertain.add(sheetNameKey(name));
      continue;
    }
    addName(position === undefined ? null : idOf(book.sheets[position]!), name, {
      kind: 'defined',
      text: decodeXstring(text),
    });
  }
  // The relationship type is exact (Part 4, 10.2.21). Compare the media type as the
  // table reader does (ECMA-376 Part 2, 6.2.3 and Part 1, 12.3.21).
  const isTable = tableContentTypeTest();
  for (const entry of book.sheets) {
    if (!entry.partName || entry.kind !== 'worksheet') continue;
    for (const rel of relationshipsOf(pkg, entry.partName)) {
      if (rel.external || rel.type !== TABLE_REL || !rel.target) continue;
      if (!isTable(contentTypeOf(pkg, rel.target))) continue;
      // Core keeps a table part as bytes; the bounded XML reader of core reads it here.
      const bytes = binaryPartOf(pkg, rel.target);
      const part = bytes ? parseXmlPart(rel.target, decodeXml(bytes)) : undefined;
      const root = part?.ok ? part.part.root : undefined;
      if (!root || root.ns !== NS.x || root.local !== 'table') continue;
      const display = attr(root, 'displayName');
      if (display) addName(null, decodeXstring(display), { kind: 'table' });
    }
  }

  function* positions(): Iterable<FormulaCell | undefined> {
    for (let ordinal = 0; ordinal < ids.length; ++ordinal) {
      yield undefined;
      const data = dataAt(ordinal);
      if (!data.index) continue;
      for (const key of data.keys) {
        yield undefined;
        const entry = data.index.cells.get(key)!;
        if (cellHasFormula(entry.el))
          yield { sheet: data.id, row: entry.row, col: entry.col, available: data.available };
      }
    }
  }
  const source: CellSource = {
    sheet(key: string): SheetLookup {
      const ordinal = byKey.get(key);
      if (ordinal === undefined) return undefined;
      if (ordinal === null) return { unavailable: true };
      const data = dataAt(ordinal);
      return data.available ? { id: data.id } : { unavailable: true };
    },
    cell,
    cells,
    pendingCodeUnits: (id, row, col) => byId(id)?.pending.get(cellKey(row, col))?.text.length ?? 0,
    name: (key, scope) =>
      allUncertain || uncertain.has(key) ? AMBIGUOUS_NAME : names.get(scope)?.get(key),
    *formulas() {
      for (const place of positions()) if (place) yield place;
    },
    *formulaSteps() {
      // Bindings can refer forward to any sheet. Prepare these first so
      // sheet lookup cannot trigger a second unmetered scan inside a bind.
      for (let ordinal = 0; ordinal < ids.length; ++ordinal) {
        yield undefined;
        yield* prepare(ordinal);
      }
      yield* positions();
    },
  };
  sharedMasters.set(source, (id, row, col) => {
    const master = byId(id)?.masters.get(cellKey(row, col));
    return master === undefined ? undefined : { row: rowOf(master), col: master % MAX_COLS };
  });
  sources.set(state, Object.freeze(source));
  return source;
}

const sources = new WeakMap<SnapshotState, CellSource>();

type MasterLookup = (
  sheet: SheetId,
  row: number,
  col: number
) => { row: number; col: number } | undefined;
const sharedMasters = new WeakMap<CellSource, MasterLookup>();

/**
 * The master cell of a shared formula child (`@t="shared"` with no `@ref`, `CT_CellFormula`,
 * ECMA-376 Part 1, 18.3.1.40): the child reads the formula of its master, so an owner rule or an
 * ambiguity of the master applies to the child too. Undefined for any other cell, or for a source
 * that `snapshotCellSource` did not make.
 */
export function sharedMasterOf(
  source: CellSource,
  sheet: SheetId,
  row: number,
  col: number
): { row: number; col: number } | undefined {
  return sharedMasters.get(source)?.(sheet, row, col);
}
