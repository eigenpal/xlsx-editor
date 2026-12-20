/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cached results write of core for one save plan (server task 2.4; design section 5). A pure
// mapping from the plan of `workbook-results/save-plan.ts` to `CachedResults` of
// `@xlsx-editor.dev/core/store`, checked against the pinned package that the write applies to.
//
// - A sheet is named by its raw `x:sheet/@name` (`CT_Sheet`, ECMA-376 Part 1, 18.2.19) in the
//   pinned package, found by its position, because core finds a sheet by that name. The decoded
//   name (`ST_Xstring`, 22.9.2.19) must be the name of the snapshot sheet at that position.
// - A cell names its formula by `x:f/@t` (`ST_CellFormulaType`, 18.18.6) and its decoded text
//   (`CT_CellFormula`, 18.3.1.40), as the snapshot source gives them; for a shared child, the
//   text of its master moved by its offset. Core refuses a cell whose formula differs.
// - A current value becomes a typed result for `x:v` (18.3.1.96) with the cell type of
//   `ST_CellType` (18.18.11). A text longer than a cell can hold (32,767 UTF-16 code units, the
//   cell text limit of core) is not written: its sheet and the workbook are not current, and the
//   result lists the cell as `uncached`. The cell keeps the previous value of its formula that
//   the plan gives for it, as a previous value, or else its prior cache.
// - A worksheet whose `x:sheetCalcPr` the write cannot update without doubt (`calc-properties.ts`)
//   is not named: it keeps its flag and its cells, each write on it is listed as `uncached`, and
//   the workbook is not current.
// - A previous value (`previous: true`) is written as the cache of its cell, but it is never
//   current: its sheet must be one whose flag the plan sets, and the workbook is not current.
// - The plan names each worksheet to clear as current, and each worksheet to set as not current,
//   which sets its `fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79). A worksheet to keep is not
//   named, so it keeps its flag, and must have no write. A plan of kept caches records an
//   incomplete workbook in `x:calcPr` (`CT_CalcPr`, 18.2.2). A sheet that is not a worksheet is
//   never named: core keeps its flags.
import {
  decodeXstring,
  formatCellRef,
  workbookIndex,
  xmlPartOf,
  type CachedCell,
  type CachedResult,
  type CachedResults,
  type CachedSheet,
  type XlsxPackage,
} from '@xlsx-editor.dev/core/store';
import type { SheetId } from '../formula-engine/source';
import { snapshotCellSource } from '../workbook-source/sheet-reader';
import {
  MAX_CACHED_TEXT,
  type CacheValue,
  type CacheWrite,
  type CacheWritePlan,
} from '../workbook-results/save-plan';
import { calcPropertyAmbiguous } from './calc-properties';

export { MAX_CACHED_TEXT };

/** A value of the plan that the save copy does not write, and why. */
export interface UncachedCell {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  /**
   * `text-too-long`: a current text longer than a cell holds. `ambiguous-sheet-flag`: a value on a
   * worksheet whose calculation property the write cannot update without doubt.
   */
  readonly reason: 'text-too-long' | 'ambiguous-sheet-flag';
}

/** One cell of the write, as core names it in a refusal. */
export interface WrittenCell {
  readonly at: string;
  /** The write holds a value, including any previous value used in its place. */
  readonly written: boolean;
  /** The plan already records this cell as uncached, even if an older value fits. */
  readonly skipped: boolean;
  readonly previous: boolean;
}

export type CachedResultsOf =
  | {
      readonly ok: true;
      readonly results: CachedResults;
      /** The caches written, previous values included. */
      readonly written: number;
      /** The previous values written: caches that are not current. */
      readonly previous: number;
      readonly uncached: readonly UncachedCell[];
      /** Each cell of the write: `<raw sheet name>!<ref>`, whether it has a result, and its kind. */
      readonly cells: readonly WrittenCell[];
    }
  | {
      readonly ok: false;
      /**
       * `pin-mismatch`: the pinned package does not hold the snapshot's sheets or formulas.
       * `bad-plan`: a write is on a sheet that the plan keeps, or a previous value is on a sheet
       * that the plan clears.
       */
      readonly code: 'pin-mismatch' | 'bad-plan';
    };

const resultOf = (cache: CacheValue): CachedResult =>
  cache.type === 'n'
    ? { type: 'number', value: cache.value }
    : cache.type === 'str'
      ? { type: 'string', value: cache.text }
      : cache.type === 'b'
        ? { type: 'boolean', value: cache.value }
        : { type: 'error', value: cache.code };

/** The cached results write of `plan` over `pinned`, the package of `plan.pin.snapshot`. */
export function cachedResultsOf(plan: CacheWritePlan, pinned: XlsxPackage): CachedResultsOf {
  const { snapshot } = plan.pin;
  const index = workbookIndex(pinned);
  const source = snapshotCellSource(snapshot);
  if (!index || !source || index.sheets.length !== snapshot.sheets.length)
    return { ok: false, code: 'pin-mismatch' };
  // The raw name of each snapshot sheet, by position.
  const raw = new Map<SheetId, string>();
  for (const s of snapshot.sheets) {
    const entry = index.sheets[s.ordinal]!;
    if (decodeXstring(entry.name) !== s.name) return { ok: false, code: 'pin-mismatch' };
    raw.set(s.id, entry.name);
  }
  const flags = new Map(plan.sheets.map((s) => [s.id, s.fullCalcOnLoad]));
  // The worksheets whose `x:sheetCalcPr` the write cannot update without doubt.
  const ambiguous = new Set<SheetId>();
  for (const s of snapshot.sheets) {
    if (!s.worksheet) continue;
    const root = xmlPartOf(pinned, index.sheets[s.ordinal]!.partName)?.root;
    if (calcPropertyAmbiguous(root, 'sheetCalcPr')) ambiguous.add(s.id);
  }
  const cells = new Map<SheetId, CachedCell[]>();
  const uncached: UncachedCell[] = [];
  const notCurrent = new Set<SheetId>();
  let previous = 0;
  const written: WrittenCell[] = [];
  const keyOf = (w: CacheWrite) => `${w.sheet}\u0000${w.row}\u0000${w.col}`;
  const tooLong = (cache: CacheValue) =>
    cache.type === 'str' && cache.text.length > MAX_CACHED_TEXT;
  // The previous value of each cell, for a current value of the same cell that no cell can hold.
  const previousAt = new Map<string, CacheWrite>();
  for (const w of plan.writes) if (w.previous) previousAt.set(keyOf(w), w);
  const taken = new Set<CacheWrite>();
  const skip = (w: CacheWrite, reason: UncachedCell['reason']) =>
    uncached.push(Object.freeze({ sheet: w.sheet, row: w.row, col: w.col, reason }));
  for (const w of plan.writes) {
    if (taken.has(w)) continue;
    // A write names a worksheet of the snapshot at its position: no write is dropped.
    const info = snapshot.sheets[w.ordinal];
    if (!info || info.id !== w.sheet || !info.worksheet) return { ok: false, code: 'pin-mismatch' };
    // A worksheet that is not named keeps its cells: a write there would be dropped.
    const flag = flags.get(w.sheet);
    if (flag === undefined || flag === 'keep' || (w.previous && flag !== 'set'))
      return { ok: false, code: 'bad-plan' };
    const cell = source.cell(w.sheet, w.row, w.col);
    if (cell.kind !== 'formula' || (cell.type !== 'normal' && cell.type !== 'shared'))
      return { ok: false, code: 'pin-mismatch' };
    if (ambiguous.has(w.sheet)) {
      // A current result and its fallback both target this same blocked cell.
      const fallback = previousAt.get(keyOf(w));
      if (fallback) taken.add(fallback);
      skip(w, 'ambiguous-sheet-flag');
      continue;
    }
    let cache: CacheValue | null = w.cache;
    let isPrevious = w.previous === true;
    const oversized = tooLong(w.cache);
    if (oversized) {
      skip(w, 'text-too-long');
      notCurrent.add(w.sheet);
      // A current value that no cell can hold: the previous value of its formula, if any.
      const before = isPrevious ? undefined : previousAt.get(keyOf(w));
      if (before && !tooLong(before.cache)) {
        if (flag !== 'set') return { ok: false, code: 'bad-plan' };
        taken.add(before);
        cache = before.cache;
        isPrevious = true;
      } else cache = null;
    }
    if (cache && isPrevious) previous += 1;
    let list = cells.get(w.sheet);
    if (!list) cells.set(w.sheet, (list = []));
    const ref = formatCellRef({ row: w.row, col: w.col });
    list.push({
      ref,
      formula: { type: cell.type, text: cell.text },
      result: cache ? resultOf(cache) : null,
    });
    written.push({
      at: `${raw.get(w.sheet)!}!${ref}`,
      written: cache !== null,
      skipped: oversized,
      previous: isPrevious,
    });
  }
  const sheets: CachedSheet[] = [];
  let skipped = false;
  for (const s of plan.sheets) {
    const info = snapshot.sheets[s.ordinal];
    if (!info || info.id !== s.id) return { ok: false, code: 'pin-mismatch' };
    if (!info.worksheet || s.fullCalcOnLoad === 'keep') continue;
    // The flag of an ambiguous worksheet stays as it is: the workbook cannot be current.
    if (ambiguous.has(s.id)) {
      skipped = true;
      continue;
    }
    sheets.push({
      sheet: raw.get(s.id)!,
      current: s.fullCalcOnLoad === 'clear' && !notCurrent.has(s.id),
      cells: cells.get(s.id) ?? [],
    });
  }
  const workbookCurrent =
    plan.workbook.calcCompleted && !skipped && uncached.length === 0 && previous === 0;
  return {
    ok: true,
    results: { sheets, workbookCurrent },
    written: written.filter((w) => w.written).length,
    previous,
    uncached: Object.freeze(uncached),
    cells: Object.freeze(written),
  };
}
