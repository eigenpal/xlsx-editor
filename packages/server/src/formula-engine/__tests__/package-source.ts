/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The test `CellSource` of design D1 and D7 (workbook-formulas task 3.2): a source over the
// package of a trusted synthetic workbook, read with the store and `cellValue` of core. Tests
// may import across lanes; the engine itself never imports `cascade` (design D8).
//
// - A value cell (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) gives its `cellValue`. A date
//   cell (`@t="d"`) gives `unknown`: this source does no calendar arithmetic, and design D1
//   allows `unknown` for a date. An error value outside 18.17.3, and a value that core cannot
//   read, give `unknown`.
// - A formula cell gives the text of its `x:f` (`CT_CellFormula`, 18.3.1.40), a direct child or
//   the `x:f` of a markup-compatibility branch (`wrappedFormula` of core), and its `x:f/@t`
//   (`ST_CellFormulaType`, 18.18.6). A shared formula child ignores its own text: 18.3.1.40 makes
//   the master formula of its group (`@si`, an `xsd:unsignedInt`) override it, moved by the
//   offset of the child. `stored` is its cached `x:v` (`ST_Xstring`, 18.3.1.96), direct or of the
//   branch of a wrapped formula (`wrappedValue`), or null when it has none. An `x:is` is no
//   cached value, and a stored value that the engine cannot read is null too, so a reader gets
//   `unknown-input`, never a guess.
// - Each cell inside the `@ref` (`ST_Ref`, 18.18.62) of an array formula or a data table, other
//   than the cell of its `x:f`, is `unknown`, with or without an `x:c`. A cell reference of an
//   `@ref` reads without case, with `$`, and with leading zeros in its row.
// - A worksheet that this source cannot read with one meaning is unavailable: by key, its cells
//   are `unknown`, and its formulas are not available. These are a problem of the sheet index
//   of core (a duplicate cell, rows out of order), an `x:f/@t` outside `ST_CellFormulaType`, an
//   `x:f` in a cell of `@t="inlineStr"` (18.3.1.4 allows only `x:is` there), a shared group with
//   no master, two masters, or a child outside the `@ref` of its master, and an array formula or
//   data table with no `@ref` that names a range. A sheet whose part is not a worksheet is
//   unavailable too. Two sheets of one key (`sheetNameKey`) are unavailable by key, and two
//   sheets of one exact name get two ids.
// - Defined names (`x:definedName`, `CT_DefinedName`, 18.2.5) by scope and key; `@localSheetId`
//   is an `xsd:unsignedInt`. A table name is `x:table/@displayName` (`CT_Table`, 18.5.1.2;
//   `ST_Xstring`) of a Table Definition part (12.3.21): the target of a worksheet relationship of
//   the table type, with the table content type and an `x:table` root. It is in the workbook
//   scope. Two names of one key are `ambiguous`.
import {
  MAX_COLS,
  MAX_ROWS,
  NS,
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
  moveFormula,
  parseXmlPart,
  readXlsx,
  relationshipsOf,
  sheetIndex,
  sheetNameKey,
  textOf,
  workbookIndex,
  xmlPartOf,
  type Element,
  type SheetIndex,
  type WorkbookIndex,
  type XlsxPackage,
} from '@xlsx-editor.dev/core/store';
import { cellValue } from '@xlsx-editor.dev/core/cascade';
import {
  wrappedArrayRefs,
  wrappedFormula,
  wrappedValue,
} from '../../../../core/src/store/workbook/cell-formula.ts';
import {
  TABLE_REL,
  tableContentTypeTest,
} from '../../../../core/src/store/workbook/table-types.ts';
import { isFormulaError, type CalculatedValue } from '../../formula/formula-values';
import type {
  CellArea,
  CellSource,
  FormulaCell,
  FormulaType,
  NameInput,
  SheetId,
  SheetLookup,
  SourceCell,
} from '../source';

const FORMULA_TYPES: ReadonlySet<string> = new Set(['normal', 'shared', 'array', 'dataTable']);

/** An array formula or data table range, and the cell of its `x:f`. */
interface Block extends CellArea {
  readonly row: number;
  readonly col: number;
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
  readonly blocks: readonly Block[];
  /** Each formula cell by key. */
  readonly formulas: ReadonlyMap<number, FormulaRead>;
}

const UNKNOWN: SourceCell = { kind: 'unknown' };
const EMPTY: SourceCell = { kind: 'empty' };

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

/** The sheet of a worksheet part: its cells, ranges, and formulas, or unavailable. */
function sheetData(
  pkg: XlsxPackage,
  book: WorkbookIndex,
  partName: string | undefined,
  id: SheetId,
  worksheet: boolean
): SheetData {
  const part = xmlPartOf(pkg, partName);
  const index = part && child(part.root, 'x:sheetData') ? sheetIndex(part) : undefined;
  const keys = index ? [...index.cells.keys()].sort((a, b) => a - b) : [];
  const blocks: Block[] = [];
  const formulas = new Map<number, FormulaRead>();
  const unavailable = (): SheetData => ({
    id,
    available: false,
    index,
    keys,
    blocks: [],
    formulas,
  });
  if (!worksheet || !part || !index || index.problems.length > 0) return unavailable();

  const masters = new Map<number, { row: number; col: number; text: string; area: CellArea }>();
  const sharedChildren: { key: number; row: number; col: number; si: number }[] = [];
  const read = new Map<number, { f: Element; type: FormulaType; el: Element }>();
  for (const key of keys) {
    const entry = index.cells.get(key)!;
    if (!cellHasFormula(entry.el)) continue;
    if (attr(entry.el, 't') === 'inlineStr') return unavailable();
    const f = child(entry.el, 'x:f') ?? wrappedFormula(entry.el);
    const t = attr(f, 't') ?? 'normal';
    if (!f || !FORMULA_TYPES.has(t)) return unavailable();
    const type = t as FormulaType;
    read.set(key, { f, type, el: entry.el });
    if (type === 'array' || type === 'dataTable') {
      const area = refArea(attr(f, 'ref'));
      if (!area) return unavailable();
      blocks.push({ ...area, row: entry.row, col: entry.col });
    }
    for (const ref of wrappedArrayRefs(entry.el)) {
      const area = refArea(ref);
      if (!area) return unavailable();
      blocks.push({ ...area, row: entry.row, col: entry.col });
    }
    if (type === 'shared') {
      const si = unsignedInt(attr(f, 'si'));
      if (si === undefined) return unavailable();
      if (attr(f, 'ref') !== undefined) {
        const area = refArea(attr(f, 'ref'));
        const text = decodeXstring(textOf(f));
        if (!area || masters.has(si) || text.length === 0) return unavailable();
        masters.set(si, { row: entry.row, col: entry.col, text, area });
      } else sharedChildren.push({ key, row: entry.row, col: entry.col, si });
    }
  }
  const texts = new Map<number, string>();
  for (const c of sharedChildren) {
    const master = masters.get(c.si);
    const inside =
      master !== undefined &&
      c.row >= master.area.top &&
      c.row <= master.area.bottom &&
      c.col >= master.area.left &&
      c.col <= master.area.right;
    if (!master || !inside) return unavailable();
    const moved = moveFormula(master.text, { rows: c.row - master.row, cols: c.col - master.col });
    if (!moved.ok) return unavailable();
    texts.set(c.key, moved.text);
  }
  for (const [key, { f, type, el }] of read) {
    const direct = child(el, 'x:f') !== undefined;
    const cached = child(el, 'x:v') ?? (direct ? undefined : wrappedValue(el));
    const stored = cached ? readValue(cellValue(pkg, book, el, false).value) : undefined;
    formulas.set(key, {
      text: texts.get(key) ?? decodeXstring(textOf(f)),
      type,
      stored: stored && stored !== 'empty' ? stored : null,
    });
  }
  return { id, available: true, index, keys, blocks, formulas };
}

/** A `CellSource` over the package of a trusted synthetic workbook. */
export function packageSource(bytes: Uint8Array): CellSource {
  const result = readXlsx(bytes);
  if (!result.ok) throw new Error('packageSource: the package cannot be read');
  const pkg = result.pkg;
  const book = workbookIndex(pkg);
  if (!book) throw new Error('packageSource: the package has no workbook');
  // A sheet name is an `ST_Xstring` (`CT_Sheet`, 18.2.19): its escapes decode once here.
  const sheetNames = book.sheets.map((entry) => decodeXstring(entry.name));
  const exact = new Map<string, number>();
  for (const name of sheetNames) exact.set(name, (exact.get(name) ?? 0) + 1);
  // A sheet of a unique name has that name as its id. Two sheets of one exact name get ids by
  // position, each checked against every name and every id already given, so ids stay unique.
  const taken = new Set<string>(sheetNames);
  const ids = sheetNames.map((name, i) => {
    if (exact.get(name) === 1) return name;
    let id = `[${i}]${name}`;
    for (let k = 1; taken.has(id); k += 1) id = `[${i}.${k}]${name}`;
    taken.add(id);
    return id;
  });
  const idOf = (entry: (typeof book.sheets)[number]): SheetId => ids[entry.index]!;
  const sheets = book.sheets.map((entry) =>
    sheetData(pkg, book, entry.partName, idOf(entry), entry.kind === 'worksheet')
  );
  const byId = new Map<SheetId, SheetData>(sheets.map((s) => [s.id, s]));
  // Resolve a prefix once per sheet. Keep collisions unavailable in either sheet order.
  const byKey = new Map<string, SheetId | null>();
  for (const [i, sheet] of sheets.entries()) {
    const key = sheetNameKey(sheetNames[i]!);
    byKey.set(key, sheet.available && !byKey.has(key) ? sheet.id : null);
  }

  const blockAt = (data: SheetData, row: number, col: number): boolean =>
    data.blocks.some(
      (b) =>
        row >= b.top &&
        row <= b.bottom &&
        col >= b.left &&
        col <= b.right &&
        !(row === b.row && col === b.col)
    );

  function cell(id: SheetId, row: number, col: number): SourceCell {
    const data = byId.get(id);
    if (!data?.available || !data.index) return UNKNOWN;
    if (blockAt(data, row, col)) return UNKNOWN;
    const key = cellKey(row, col);
    const formula = data.formulas.get(key);
    if (formula) return { kind: 'formula', ...formula };
    const entry = data.index.cells.get(key);
    if (!entry) return EMPTY;
    const resolved = cellValue(pkg, book!, entry.el, false);
    if (resolved.problem) return UNKNOWN;
    const value = readValue(resolved.value);
    return value === undefined ? UNKNOWN : value === 'empty' ? EMPTY : value;
  }

  /**
   * The positions of an area in sheet order: each existing cell, and each position of a block
   * range. Lazy: a reader that stops at its first `unknown` reads no further position.
   */
  function* cells(id: SheetId, area: CellArea) {
    const data = byId.get(id);
    if (!data?.available) {
      // An unavailable sheet gives its first position as unknown, and a reader stops there.
      if (data) yield { row: area.top, col: area.left, input: UNKNOWN };
      return;
    }
    const keys = data.keys;
    let i = lowerBound(keys, cellKey(area.top, 0));
    const blocks = data.blocks.filter(
      (b) =>
        b.top <= area.bottom && b.bottom >= area.top && b.left <= area.right && b.right >= area.left
    );
    let row = area.top;
    while (row <= area.bottom) {
      const nextKey = i < keys.length ? rowOf(keys[i]!) : Infinity;
      let nextBlock = Infinity;
      for (const b of blocks)
        if (b.bottom >= row) nextBlock = Math.min(nextBlock, Math.max(b.top, row));
      row = Math.min(nextKey, nextBlock);
      if (row > area.bottom) return;
      const cols: number[] = [];
      while (i < keys.length && rowOf(keys[i]!) === row) {
        const col = keys[i]! % MAX_COLS;
        if (col >= area.left && col <= area.right) cols.push(col);
        i += 1;
      }
      const spans = blocks
        .filter((b) => b.top <= row && b.bottom >= row)
        .map((b) => [Math.max(b.left, area.left), Math.min(b.right, area.right)] as const);
      let k = 0;
      let col = area.left;
      for (;;) {
        while (k < cols.length && cols[k]! < col) k += 1;
        let next = k < cols.length ? cols[k]! : Infinity;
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
    scoped.set(key, scoped.has(key) ? { kind: 'ambiguous' } : input);
  };
  const workbookRoot = xmlPartOf(pkg, book.mainPart)?.root;
  for (const el of children(child(workbookRoot, 'x:definedNames'), 'x:definedName')) {
    // The name and the text of a defined name are `ST_Xstring` (`CT_DefinedName`, 18.2.5).
    const raw = attr(el, 'name');
    if (!raw) continue;
    const name = decodeXstring(raw);
    const local = attr(el, 'localSheetId');
    const position = unsignedInt(local);
    if (local !== undefined && (position === undefined || book.sheets[position] === undefined))
      continue;
    addName(position === undefined ? null : idOf(book.sheets[position]!), name, {
      kind: 'defined',
      text: decodeXstring(textOf(el)),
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

  return {
    sheet(key: string): SheetLookup {
      const id = byKey.get(key);
      if (id === undefined) return undefined;
      return id === null ? { unavailable: true } : { id };
    },
    cell,
    cells,
    name: (key, scope) => names.get(scope)?.get(key),
    *formulas(): Iterable<FormulaCell> {
      for (const data of sheets) {
        if (!data.index) continue;
        for (const key of data.keys) {
          const entry = data.index.cells.get(key)!;
          if (cellHasFormula(entry.el))
            yield { sheet: data.id, row: entry.row, col: entry.col, available: data.available };
        }
      }
    },
  };
}
