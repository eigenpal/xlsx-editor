/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bounded pages of the stored values of a snapshot (server task 2.2; design section 2, items 1
// and 6). A read never evaluates a formula and never walks the grid: it visits the existing
// cells of the area in sheet order (row, then column), with one search for each row it skips.
//
// - A value is the stored value of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4; `ST_CellType`,
//   18.18.11) as `cellValue` of core reads it. For a formula cell (`x:f`, `CT_CellFormula`,
//   18.3.1.40) it is the cached `x:v` (18.3.1.96), an imported value: `origin: 'stored'`. A formula
//   with no `x:v` has the value `none`. A cell with neither a value nor a formula is not listed.
// - `stale` is the stale state of the file: the `fullCalcOnLoad` flag of `x:calcPr` (`CT_CalcPr`,
//   18.2.2) or `x:sheetCalcPr` (`CT_SheetCalcPr`, 18.3.1.79), or a formula with no `x:v`. A value
//   of a proof layer of the same snapshot is `origin: 'proven'` and not stale. A flag is never a
//   proof. The output of a pivot table (`x:location/@ref`, `CT_Location`, 18.10.1.49) keeps these
//   rules and is stale too when its report can be; a cell inside the `@ref` of an array formula or
//   a data table (`ST_Ref`, 18.18.62), other than its master, is stale when a flag asks for
//   calculation. Each such cell has `derived` set, with or without a flag.
// - A worksheet with no single `x:sheetData` (`CT_Worksheet`, 18.3.1.99), with a problem in its
//   core sheet index, or with array ranges that cannot be indexed is refused as
//   `unavailable-sheet`, never read as an empty complete page.
// - Values are frozen: a shared string item is sized once for all the cells that name it.
// - A page holds at most `maxCells` cells and `maxBytes` bytes of the encoding estimate below.
//   `next` names the first position that the page did not examine; a read from it continues
//   with no gap and no repeat. A cursor names the revision, the generation, the sheet, and the
//   area, and is refused for any other read.
import {
  MAX_COLS,
  MAX_ROWS,
  attr,
  cellHasFormula,
  cellKey,
  type Element,
} from '@xlsx-editor.dev/core/store';
import { cellStringItem, cellValue } from '@xlsx-editor.dev/core/cascade';
import type { CalculatedValue } from '../formula/formula-values';
import { proofMismatch, type ProofLayer } from './proven-source';
import { blocksOf } from './sheet-reader';
import {
  reportAt,
  sheetIndexOf,
  snapshotState,
  sortedKeys,
  valueOpaque,
  type WorkbookSnapshot,
} from './snapshot';

/** The most cells of one page. */
export const READ_MAX_CELLS = 4096;
/** The most bytes of one page: one transport page of the job channel (design section 6). */
export const READ_MAX_BYTES = 256 * 1024;
/** The most cell keys that one page visits, listed or not. */
export const READ_MAX_VISITS = 65_536;
/** The longest text of one value, in UTF-8 bytes. A longer value is `too-large`, never cut. */
export const READ_MAX_VALUE_BYTES = 64 * 1024;
/** The estimate of a page header: revision, generation, sheet, cursor, and flags. */
export const PAGE_HEADER_BYTES = 64;
/** The estimate of one cell without its text: row, column, kind, flags, and a number. */
export const CELL_BYTES = 24;
/** The smallest page bound: a header and one cell without text. */
export const MIN_PAGE_BYTES = PAGE_HEADER_BYTES + CELL_BYTES;

export type StoredValue =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'string'; readonly value: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly value: string }
  /** `t="d"`: the ISO 8601 text as stored. */
  | { readonly kind: 'date'; readonly value: string }
  /** A formula with no cached value. */
  | { readonly kind: 'none' }
  /** A value that core cannot read. */
  | { readonly kind: 'unknown' }
  /** A text of more than `READ_MAX_VALUE_BYTES` UTF-8 bytes, with its UTF-16 length. */
  | { readonly kind: 'too-large'; readonly codeUnits: number };

export interface ReadCell {
  readonly row: number;
  readonly col: number;
  readonly value: StoredValue;
  readonly formula: boolean;
  /** `stored`: as the file holds it, an imported value. `proven`: a result of the proof layer. */
  readonly origin: 'stored' | 'proven';
  readonly stale: boolean;
  /**
   * The cell is output of an array formula or data table range (`array`), which the
   * `fullCalcOnLoad` flags make stale as a formula result, or of a pivot table (`report`), whose
   * stale state comes from the report preview of core. Null for any other cell.
   */
  readonly derived: 'array' | 'report' | null;
}

/** Where a read continues: the first position that the previous page did not examine. */
export interface ReadCursor {
  readonly revision: number;
  readonly generation: number;
  readonly sheet: number;
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
  readonly row: number;
  readonly col: number;
}

export interface ReadRequest {
  readonly revision: number;
  /** The generation of the proof layer, or 0 for none. */
  readonly generation: number;
  /** The 0-based sheet ordinal of the snapshot. */
  readonly sheet: number;
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
  readonly after?: ReadCursor;
  readonly maxCells?: number;
  readonly maxBytes?: number;
}

export interface ReadPage {
  readonly revision: number;
  readonly generation: number;
  readonly sheet: number;
  readonly cells: readonly ReadCell[];
  readonly next: ReadCursor | null;
  readonly complete: boolean;
  readonly work: {
    readonly keysVisited: number;
    readonly bytes: number;
    /** UTF-16 code units read to size text values; a cached shared item value reads none. */
    readonly textUnits: number;
  };
}

export type ReadRefusal =
  | 'unknown-snapshot'
  | 'proof-snapshot'
  | 'proof-revision'
  | 'stale-revision'
  | 'stale-generation'
  | 'unknown-sheet'
  /** The cell index of the sheet has problems (core `SheetIndex.problems`): no exact read. */
  | 'unavailable-sheet'
  | 'bad-area'
  | 'bad-limit'
  | 'cursor-mismatch'
  | 'page-too-small';

export type ReadResult =
  | { readonly ok: true; readonly page: ReadPage }
  | { readonly ok: false; readonly refusal: ReadRefusal };

const isInt = (n: unknown, lo: number, hi: number): n is number =>
  typeof n === 'number' && Number.isInteger(n) && n >= lo && n <= hi;

/** A value with its page bytes and the code units read to size it. */
interface Sized {
  readonly value: StoredValue;
  readonly bytes: number;
  readonly units: number;
}

/**
 * Read once up to the byte limit. An escape in x:t (ST_Xstring, ECMA-376 Part 1, 18.4.12
 * and 22.9.2.19) can decode to a lone surrogate. It has no UTF-8 representation. Mark that
 * value unknown instead of substituting a character or rejecting its whole page.
 */
function utf8Within(text: string, limit: number): { bytes: number; units: number } {
  let n = 0;
  let i = 0;
  for (; i < text.length && n <= limit; i += 1) {
    const c = text.charCodeAt(i);
    if (c < 0x80) n += 1;
    else if (c < 0x800) n += 2;
    else if (c >= 0xd800 && c <= 0xdfff) {
      if (c > 0xdbff || i + 1 === text.length) return { bytes: -1, units: i + 1 };
      const d = text.charCodeAt(i + 1);
      if (d >= 0xdc00 && d <= 0xdfff) {
        n += 4;
        i += 1;
      } else return { bytes: -1, units: i + 2 };
    } else n += 3;
  }
  return { bytes: n, units: i };
}

/**
 * A text value, or `too-large`. A text of more code units than the bound has more UTF-8 bytes
 * too, so it is not read. Any other text is read at most to the bound.
 */
function sizedText(kind: 'string' | 'error' | 'date', text: string): Sized {
  const tooLarge = (units: number): Sized =>
    Object.freeze({
      value: Object.freeze({ kind: 'too-large', codeUnits: text.length }),
      bytes: CELL_BYTES,
      units,
    });
  if (text.length > READ_MAX_VALUE_BYTES) return tooLarge(0);
  const { bytes, units } = utf8Within(text, READ_MAX_VALUE_BYTES);
  if (bytes < 0)
    return Object.freeze({
      value: Object.freeze({ kind: 'unknown' }),
      bytes: CELL_BYTES,
      units,
    });
  return bytes > READ_MAX_VALUE_BYTES
    ? tooLarge(units)
    : Object.freeze({
        value: Object.freeze({ kind, value: text }),
        bytes: CELL_BYTES + bytes,
        units,
      });
}

// Each value is frozen: a cached item value is shared by many cells and many reads.
const plain = (value: StoredValue): Sized =>
  Object.freeze({ value: Object.freeze(value), bytes: CELL_BYTES, units: 0 });

function provenValue(value: CalculatedValue): Sized {
  switch (value.kind) {
    case 'number':
      return plain({ kind: 'number', value: value.value });
    case 'boolean':
      return plain({ kind: 'boolean', value: value.value });
    case 'string':
      return sizedText('string', value.text);
    case 'error':
      return sizedText('error', value.code);
  }
}

/** The stored value of a cell as `cellValue` reads it, or undefined for an empty cell. */
function storedValue(resolved: ReturnType<typeof cellValue>): Sized | undefined {
  if (resolved.problem) return plain({ kind: 'unknown' });
  const v = resolved.value;
  switch (v.kind) {
    case 'empty':
      return resolved.formula ? plain({ kind: 'none' }) : undefined;
    case 'number':
      return plain({ kind: 'number', value: v.value });
    case 'boolean':
      return plain({ kind: 'boolean', value: v.value });
    case 'string':
      return sizedText('string', v.text);
    case 'error':
      return sizedText('error', v.code);
    case 'date':
      return sizedText('date', v.iso);
  }
}

/**
 * The sized value of each shared string item (`x:si`, `CT_Rst`, ECMA-376 Part 1, 18.4.8), read
 * once: many cells can name one item. The value depends on the item element only, which never
 * changes.
 */
const itemValues = new WeakMap<Element, Sized>();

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

/** One page of the stored values of an area of a worksheet of a snapshot. */
export function readStoredPage(
  snapshot: WorkbookSnapshot,
  proof: ProofLayer | null,
  request: ReadRequest
): ReadResult {
  const refuse = (refusal: ReadRefusal): ReadResult => ({ ok: false, refusal });
  const state = snapshotState(snapshot);
  if (!state) return refuse('unknown-snapshot');
  const mismatch = proof ? proofMismatch(snapshot, proof) : undefined;
  if (mismatch) return refuse(mismatch);
  const generation = proof?.generation ?? 0;
  const { revision, sheet, r0, c0, r1, c1, after } = request;
  if (revision !== snapshot.revision) return refuse('stale-revision');
  if (request.generation !== generation) return refuse('stale-generation');
  const info = isInt(sheet, 0, snapshot.sheets.length - 1) ? snapshot.sheets[sheet] : undefined;
  if (!info?.worksheet) return refuse('unknown-sheet');
  if (!isInt(r0, 0, MAX_ROWS - 1) || !isInt(r1, r0, MAX_ROWS - 1)) return refuse('bad-area');
  if (!isInt(c0, 0, MAX_COLS - 1) || !isInt(c1, c0, MAX_COLS - 1)) return refuse('bad-area');
  const maxCells = request.maxCells ?? READ_MAX_CELLS;
  const maxBytes = request.maxBytes ?? READ_MAX_BYTES;
  // A page holds its header and one cell at least, so an empty page never passes its bound.
  if (!isInt(maxCells, 1, READ_MAX_CELLS) || !isInt(maxBytes, MIN_PAGE_BYTES, READ_MAX_BYTES))
    return refuse('bad-limit');
  let row = r0;
  let col = c0;
  if (after !== undefined) {
    // Each field of the cursor is read once, so the position that is checked is the position
    // that the read starts at, even when a field gives another value on a second read.
    const {
      revision: rev,
      generation: gen,
      sheet: ask,
      r0: ar0,
      c0: ac0,
      r1: ar1,
      c1: ac1,
    } = after;
    const { row: afterRow, col: afterCol } = after;
    const same =
      rev === revision &&
      gen === generation &&
      ask === sheet &&
      ar0 === r0 &&
      ac0 === c0 &&
      ar1 === r1 &&
      ac1 === c1;
    if (!same || !isInt(afterRow, r0, r1) || !isInt(afterCol, c0, c1))
      return refuse('cursor-mismatch');
    row = afterRow;
    col = afterCol;
  }

  const cursor = (at: { row: number; col: number }): ReadCursor =>
    Object.freeze({ revision, generation, sheet, r0, c0, r1, c1, row: at.row, col: at.col });
  const cells: ReadCell[] = [];
  let bytes = PAGE_HEADER_BYTES;
  let visits = 0;
  let textUnits = 0;
  const finish = (next: { row: number; col: number } | null): ReadResult => ({
    ok: true,
    page: Object.freeze({
      revision,
      generation,
      sheet,
      cells: Object.freeze(cells),
      next: next ? cursor(next) : null,
      complete: next === null,
      work: Object.freeze({ keysVisited: visits, bytes, textUnits }),
    }),
  });

  // A worksheet with no single `x:sheetData`, with index problems, or with array ranges that
  // cannot be indexed (a master with no range, or too many ranges) has no single set of cells.
  const index = sheetIndexOf(state, sheet);
  if (!index || index.problems.length > 0) return refuse('unavailable-sheet');
  const blocks = blocksOf(state, sheet, index);
  if (!blocks) return refuse('unavailable-sheet');
  const keys = sortedKeys(state, sheet, index);
  const book = state.book;
  let i = lowerBound(keys, cellKey(row, col));
  for (;;) {
    if (i >= keys.length) return finish(null);
    if (visits >= READ_MAX_VISITS) return finish({ row, col });
    visits += 1;
    const key = keys[i]!;
    const at = { row: Math.floor(key / MAX_COLS), col: key % MAX_COLS };
    if (at.row > r1) return finish(null);
    if (at.col < c0) {
      // Before the area on its row: search for the start of the area on that row.
      ({ row, col } = { row: at.row, col: c0 });
      i = lowerBound(keys, cellKey(row, col));
      continue;
    }
    if (at.col > c1) {
      // Past the area on its row: the row is done.
      if (at.row === r1) return finish(null);
      ({ row, col } = { row: at.row + 1, col: c0 });
      i = lowerBound(keys, cellKey(row, col));
      continue;
    }
    const entry = index.cells.get(key)!;
    const report = reportAt(state, info.name, at.row, at.col);
    const formula = cellHasFormula(entry.el);
    // Only a normal or shared formula outside a report can have a proof (`proofLayer`).
    const proven = formula && !report ? proof?.get(info.id, at.row, at.col) : undefined;
    let made: ReadCell | undefined;
    let sized: Sized | undefined;
    // The text units that this cell scanned: none for an item value from the cache.
    let scanned = 0;
    if (proven) {
      sized = provenValue(proven);
      scanned = sized.units;
      made = { ...at, value: sized.value, formula, origin: 'proven', stale: false, derived: null };
    } else {
      const item =
        attr(entry.el, 't') === 's' ? cellStringItem(state.pkg, book, entry.el) : undefined;
      const opaque = valueOpaque(state, entry.el);
      if (opaque) sized = plain({ kind: 'unknown' });
      else if (item) {
        sized = itemValues.get(item);
        if (!sized) {
          sized = storedValue(cellValue(state.pkg, book, entry.el, false));
          if (sized) (itemValues.set(item, sized), (scanned = sized.units));
        }
      } else {
        sized = storedValue(cellValue(state.pkg, book, entry.el, false));
        scanned = sized?.units ?? 0;
      }
      if (sized) {
        const none = sized.value.kind === 'none';
        // Array output: a cell inside the range of an array formula or data table, not its master,
        // also when the master is in an element that a reader can unwrap (`blocksOf`).
        const array =
          !formula &&
          !report &&
          blocks.at(at.row, at.col, (b) => b.row !== at.row || b.col !== at.col) !== undefined;
        made = {
          ...at,
          value: sized.value,
          formula,
          origin: 'stored',
          // Report output keeps the rules of its cell, and is stale too when its report can be.
          stale:
            (report?.stale ?? false) || (formula && (info.stale || none)) || (array && info.stale),
          derived: report ? 'report' : array ? 'array' : null,
        };
      }
    }
    if (made && sized) {
      textUnits += scanned;
      const size = sized.bytes;
      if (cells.length >= maxCells || bytes + size > maxBytes) {
        if (cells.length === 0) return refuse('page-too-small');
        return finish(at);
      }
      cells.push(Object.freeze(made));
      bytes += size;
    }
    i += 1;
    // The next position after this cell, in sheet order inside the area.
    ({ row, col } = at.col < c1 ? { row: at.row, col: at.col + 1 } : { row: at.row + 1, col: c0 });
    if (row > r1) return finish(null);
  }
}
