// The ranges of a selection as text and as store input: the `ST_Sqref` value that a sheet opens
// with and that the snapshot states (ECMA-376 Part 1, 18.18.76, "a sequence of cell references,
// space delimited"), the A1 reference of one range, the ops of a command that applies to every
// range, and the format limit of such a command. Split from `editor-model.ts`.

import type { GridPoint, GridRange, GridSelection } from '../contracts/index.ts';
import {
  MAX_FORMAT_NEW_CELLS,
  clearFormatsOverflow,
  formatCellRef,
  formatRangeOverflow,
  parseCellRef,
  sheetIndex,
  xmlPartOf,
  type RangeBox,
  type WorkbookOp,
  type XlsxPackage,
} from '../store/index.ts';
// Not on the public store entry: only a clear of the ranges reads the locks before the store.
import { firstLock, protectionChecks } from '../store/store/sheet-protection.ts';
// Not on the public store entry: only this module counts the cells of several ranges.
import { clearFormatsCreatedIn, type RangeBands } from '../store/store/format-range.ts';
import { clearOps, formatOps, type ClearKind } from '../automation/index.ts';
import { selectionRanges } from '../automation/structure-commands.ts';
import type { FormatPatch } from '../store/index.ts';
import { refusalOf, type EditRefusal } from './cell-input.ts';
import type { SelectionRangeInput } from './editor-instance.ts';
import {
  MAX_RANGE_PIECES,
  cellShown,
  clearFormatsRefusalOf,
  clearManyOps,
  clearPiecesOps,
  clearValuesRefusalOf,
  formatPartsRanges,
  shownOf,
  type ClearSession,
  type ShownOps,
  type ShownPlace,
} from './shown-cells.ts';
import {
  MAX_SELECTION_RANGES,
  addRange,
  isMultiRange,
  clampPoint,
  extendTo,
  rangeOf,
  selectBand,
  selectCell,
  type Merges,
} from './selection.ts';

/** A range in the store's range shape. */
export const boxOfRange = ({ start, end }: GridRange): RangeBox => [
  start.row,
  start.col,
  end.row,
  end.col,
];

/** The most characters of `x:selection/@sqref` that an open reads. */
const MAX_SQREF_CHARS = 16 * 1024;

/** The first result of `check` over the ranges of a selection that is not undefined. */
export function firstOf<T>(boxes: readonly RangeBox[], check: (box: RangeBox) => T | undefined) {
  for (const box of boxes) {
    const found = check(box);
    if (found !== undefined) return found;
  }
  return undefined;
}

/**
 * The ranges of an `ST_Sqref` value (Part 1, 18.18.76: references, space delimited), each as
 * `ST_Ref` (`A1` or `A1:B2`). It reads at most `MAX_SQREF_CHARS` characters and
 * `MAX_SELECTION_RANGES` ranges: the value is file text, so no file number sets a loop bound.
 */
export function readSqref(raw: string | undefined): GridRange[] {
  if (!raw) return [];
  const out: GridRange[] = [];
  const tokens = raw.slice(0, MAX_SQREF_CHARS).split(/\s+/, MAX_SELECTION_RANGES * 2);
  // A cut in the middle of a reference (`A1:B23` read as `A1:B2`) would name a range that the
  // file does not state, so the last reference of a cut value is left out.
  if (raw.length > MAX_SQREF_CHARS && !/\s/.test(raw[MAX_SQREF_CHARS]!)) tokens.pop();
  for (const token of tokens) {
    if (out.length >= MAX_SELECTION_RANGES) break;
    const [a, b, extra] = token.split(':', 3);
    if (!a || extra !== undefined) continue;
    const start = parseCellRef(a);
    const end = b === undefined ? start : parseCellRef(b);
    if (!start || !end) continue;
    out.push(rangeOf({ row: start.row, col: start.col }, { row: end.row, col: end.col }));
  }
  return out;
}

/** The A1 reference of a range: one cell, or `start:end`. */
export function rangeRef(range: GridRange): string {
  const a = formatCellRef(range.start);
  const b = formatCellRef(range.end);
  return a === b ? a : `${a}:${b}`;
}

/**
 * The A1 references of every range of a selection, space delimited, as `ST_Sqref` writes them
 * (Part 1, 18.18.76): `B2:C4 E5`. One range gives one reference.
 */
export function selectionSqref(sel: GridSelection): string {
  return selectionRanges(sel).map(rangeRef).join(' ');
}

/**
 * Why a format patch is refused for a selection, or null: `range-too-large` when the patch
 * would create more than `MAX_FORMAT_NEW_CELLS` cells, by the store's own count
 * (`formatRangeOverflow`), so the state and the command refuse the same ranges. The count reads
 * the cells inside the range only when the range is larger than the limit, and never walks the
 * range.
 */
export function formatRefusalOf(
  pkg: XlsxPackage,
  partName: string | undefined,
  selection: GridSelection
): EditRefusal | null {
  const ranges = selectionRanges(selection);
  if (ranges.length === 1) {
    const r = selection.range;
    if ((r.end.row - r.start.row + 1) * (r.end.col - r.start.col + 1) <= MAX_FORMAT_NEW_CELLS)
      return null;
    const part = xmlPartOf(pkg, partName);
    return part && formatRangeOverflow(sheetIndex(part), boxOfRange(r))
      ? { code: 'range-too-large' }
      : null;
  }
  // Several ranges format in one transaction, and a cell that two ranges hold is created once:
  // the new cells are the cells of the union of the ranges that no stored cell fills. They count
  // together, as one command creates at most `MAX_FORMAT_NEW_CELLS` cells.
  const cover = unionCover(ranges);
  if (cover.area <= MAX_FORMAT_NEW_CELLS) return null;
  const part = xmlPartOf(pkg, partName);
  if (!part) return null;
  const sheet = sheetIndex(part);
  // A stored cell fills at most one cell of the union: past the limit even if all of them do,
  // the refusal needs no pass over the stored cells.
  if (cover.area - sheet.cells.size > MAX_FORMAT_NEW_CELLS) return { code: 'range-too-large' };
  // One pass over the stored cells, each tested by two binary searches, not against each range.
  let existing = 0;
  for (const e of sheet.cells.values()) if (cover.holds(e.row, e.col)) existing += 1;
  return cover.area - existing > MAX_FORMAT_NEW_CELLS ? { code: 'range-too-large' } : null;
}

/**
 * The union of at most `MAX_SELECTION_RANGES` ranges: its area in cells, and whether it holds a
 * cell. The edges of the ranges cut the grid into at most 128 by 128 blocks, each inside or
 * outside every range, so the cost depends on the number of ranges, never on their size.
 */
export function unionCover(ranges: readonly GridRange[]): {
  readonly area: number;
  /** The union as row bands of column runs, for `clearFormatsCreatedIn`. */
  readonly bands: RangeBands;
  holds(row: number, col: number): boolean;
} {
  const edges = (lo: (r: GridRange) => number, hi: (r: GridRange) => number) =>
    [...new Set(ranges.flatMap((r) => [lo(r), hi(r) + 1]))].sort((a, b) => a - b);
  const rows = edges(
    (r) => r.start.row,
    (r) => r.end.row
  );
  const cols = edges(
    (r) => r.start.col,
    (r) => r.end.col
  );
  const inside = new Uint8Array(rows.length * cols.length);
  for (const r of ranges) {
    const [r0, r1] = [rows.indexOf(r.start.row), rows.indexOf(r.end.row + 1)];
    const [c0, c1] = [cols.indexOf(r.start.col), cols.indexOf(r.end.col + 1)];
    for (let i = r0; i < r1; i++) inside.fill(1, i * cols.length + c0, i * cols.length + c1);
  }
  let area = 0;
  for (let i = 0; i + 1 < rows.length; i++)
    for (let j = 0; j + 1 < cols.length; j++)
      if (inside[i * cols.length + j])
        area += (rows[i + 1]! - rows[i]!) * (cols[j + 1]! - cols[j]!);
  // The block that holds `v`: the last edge at or before it, or -1.
  const block = (edges: readonly number[], v: number) => {
    let [lo, hi] = [0, edges.length - 1];
    if (v < edges[0]!) return -1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (edges[mid]! <= v) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  };
  const bands: { top: number; bottom: number; runs: (readonly [number, number])[] }[] = [];
  for (let i = 0; i + 1 < rows.length; i++) {
    const runs: (readonly [number, number])[] = [];
    for (let j = 0; j + 1 < cols.length; j++) {
      if (!inside[i * cols.length + j]) continue;
      const last = runs[runs.length - 1];
      if (last && last[1] === cols[j]! - 1) runs[runs.length - 1] = [last[0], cols[j + 1]! - 1];
      else runs.push([cols[j]!, cols[j + 1]! - 1]);
    }
    if (runs.length) bands.push({ top: rows[i]!, bottom: rows[i + 1]! - 1, runs });
  }
  return {
    area,
    bands,
    holds(row, col) {
      const i = block(rows, row);
      const j = block(cols, col);
      return i >= 0 && j >= 0 && inside[i * cols.length + j] === 1;
    },
  };
}

/**
 * Why clearing the formats of a selection is refused, or null: `clear-too-large` when the clear
 * would create more than `MAX_FORMAT_NEW_CELLS` cells with `s="0"` (`clearFormatsOverflow` for
 * one range). The `s="0"` cells of every range of a selection of several ranges count together,
 * as one command creates them, and a cell that two ranges hold counts once. No count runs
 * while the union of the ranges holds no more cells than the limit.
 */
export function clearRefusalOf(
  part: NonNullable<ReturnType<typeof xmlPartOf>>,
  selection: GridSelection
): EditRefusal | null {
  const sheet = sheetIndex(part);
  const ranges = selectionRanges(selection);
  if (ranges.length === 1)
    return clearFormatsOverflow(part.root, sheet, boxOfRange(selection.range)) === null
      ? null
      : { code: 'clear-too-large' };
  // As for a format, a cell that two ranges hold is cleared once, so the union counts.
  const cover = unionCover(ranges);
  if (cover.area <= MAX_FORMAT_NEW_CELLS) return null;
  return clearFormatsCreatedIn(part.root, sheet, cover.bands) > MAX_FORMAT_NEW_CELLS
    ? { code: 'clear-too-large' }
    : null;
}

/** The ops of a command that applies to every range of `selection`, in the order of selection. */
export function rangeOps(
  selection: GridSelection,
  opsOf: (ref: string) => readonly WorkbookOp[]
): WorkbookOp[] {
  return selectionRanges(selection).flatMap((r) => opsOf(rangeRef(r)));
}

/**
 * A range for `rangesSelection`. With `band`, it is the whole rows or columns from `anchor` to
 * `focus`, as a heading press selects them: a reference such as `2:2` names a row (`A1-row`, ECMA-376
 * Part 1, 18.17.2.3.1), so the range does not grow over the merged ranges that it meets.
 */
export interface RangeInput extends SelectionRangeInput {
  readonly band?: 'columns' | 'rows';
}

/**
 * The selection of `selectRanges`: each range from its `anchor` to its `focus`, grown to cover the
 * merged ranges that it meets, added in order (`addRange`), and the focus corner of the last one.
 * Null for an empty list, more than `MAX_SELECTION_RANGES` ranges, or a coordinate that is not a
 * finite number. With `place`, for a reference that the user typed, the first cell that shows in
 * the last range is the active cell, so an entry goes there. The anchor stays at the typed corner,
 * so Shift and an arrow extend the range that the user typed. A range that shows no cell, such as
 * one hidden cell, keeps its first cell, and an entry there is refused (`entryRefusal`). The active
 * cell of whole rows or columns (`band`) is placed later, by `shownSelection`.
 */
export function rangesSelection(
  sheet: number,
  ranges: readonly RangeInput[],
  merges: Merges,
  place?: ShownPlace
): { readonly selection: GridSelection; readonly focus: GridPoint } | null {
  // A caller without types can pass any value: what is not a list of ranges, each with an
  // `anchor` point, is refused. `focus` can be null: it reads as absent.
  const point = (p: unknown): p is GridPoint =>
    typeof p === 'object' &&
    p !== null &&
    Number.isFinite((p as GridPoint).row) &&
    Number.isFinite((p as GridPoint).col);
  if (!Array.isArray(ranges) || ranges.length === 0 || ranges.length > MAX_SELECTION_RANGES)
    return null;
  const valid = (r: unknown) =>
    typeof r === 'object' &&
    r !== null &&
    point((r as SelectionRangeInput).anchor) &&
    ((r as SelectionRangeInput).focus == null || point((r as SelectionRangeInput).focus));
  if (!ranges.every(valid)) return null;
  let selection: GridSelection | null = null;
  for (const r of ranges) {
    let one = selectCell(sheet, r.anchor, merges);
    if (r.focus && r.band) {
      const [from, to] =
        r.band === 'columns' ? [r.anchor.col, r.focus.col] : [r.anchor.row, r.focus.row];
      one = selectBand(sheet, r.band, from, to);
    } else if (r.focus) one = extendTo(one, r.focus, merges);
    selection = selection ? addRange(selection, one.range, one.active) : one;
  }
  const last = ranges[ranges.length - 1]!;
  const focus = last.focus ? clampPoint(last.focus) : selection!.active;
  const seen = last.band ? undefined : place?.(selection!.active, selection!.range);
  // A merged range takes the entry in its top-left cell.
  if (seen) selection = { ...selection!, active: selectCell(sheet, seen, merges).active };
  return { selection: selection!, focus };
}

/** The sheet that a command edits: its package, its sheet entry, and its selection. */
interface RangeTarget {
  readonly pkg: XlsxPackage;
  readonly entry: { readonly name: string; readonly partName?: string };
  readonly selection: GridSelection;
}

/** What a command can do with the shown cells of a selection (`shown-cells.ts`). */
function shownIn(pkg: XlsxPackage, partName: string | undefined, selection: GridSelection) {
  const part = xmlPartOf(pkg, partName);
  return part ? shownOf(sheetIndex(part), selection) : ({ kind: 'all' } as const);
}

/** Whether a cell counts as shown (`cellShown`). A check gets it past the range pieces. */
export type ShownTest = (row: number, col: number) => boolean;

/**
 * The first result of `check` over the shown cells of a selection, for the snapshot. The whole
 * selection is checked first: when nothing in it blocks the command, no hidden line is read, so a
 * new selection costs what it did. Past the range pieces, the check reads the whole selection with
 * a test of each cell. A check that ignores the test keeps the result of the whole selection. With
 * `byCell`, the range pieces are read that way too, for a check whose rule differs for one cell.
 */
export function shownCheck<T>(
  pkg: XlsxPackage,
  partName: string | undefined,
  selection: GridSelection,
  check: (selection: GridSelection, shows?: ShownTest) => T | null | undefined,
  byCell = false
): T | undefined {
  const found = check(selection) ?? undefined;
  if (found === undefined) return undefined;
  const shown = shownIn(pkg, partName, selection);
  if (shown.kind === 'refused') return undefined;
  if (shown.kind === 'all') return found;
  if (shown.kind === 'pieces' && !byCell) return check(shown.selection) ?? undefined;
  return check(selection, (row, col) => cellShown(shown.sheet, row, col)) ?? undefined;
}

/**
 * Why the protection of the sheet refuses a clear of the shown cells before the store sees it, or
 * null. A selected range of one cell keeps the rule of one cell, also when hidden lines split another
 * range. A connected clear of the values is checked whole: a session changes no lock and no locked
 * cell, so the writer would give the same refusal, but only after the command was sent.
 */
function clearLockRefusal(
  { pkg, entry, selection }: RangeTarget,
  shown: ReturnType<typeof shownIn>,
  kind: ClearKind,
  ops: readonly WorkbookOp[],
  session: ClearSession | null | undefined
): EditRefusal | null {
  if (kind === 'formats') return null;
  const checked = session && kind === 'contents' ? [...ops] : [];
  if (shown.kind === 'pieces' || shown.kind === 'parts')
    for (const r of selectionRanges(selection)) {
      const { start, end } = r;
      if (start.row !== end.row || start.col !== end.col) continue;
      if (cellShown(shown.sheet, start.row, start.col))
        checked.push({ op: 'clearValues', sheet: entry.name, ref: rangeRef(r) });
    }
  const locked = firstLock(protectionChecks(), pkg, checked, 0, checked.length);
  return locked && { ...refusalOf(locked), command: kind === 'all' ? 'clearAll' : 'clear' };
}

/**
 * The shown cells of a selection for a format. Past the range pieces, ranges that overlap become
 * their union: the store applies ranges that share no cell in one pass, and a format sets the same
 * result on a cell once or twice. An outline depends on the edges of each range, so it keeps them.
 */
function shownForFormat(
  pkg: XlsxPackage,
  partName: string | undefined,
  selection: GridSelection,
  outline: boolean
) {
  const shown = shownIn(pkg, partName, selection);
  if (outline || shown.kind !== 'parts' || !isMultiRange(selection)) return shown;
  const given = selectionRanges(selection);
  const { area, bands } = unionCover(given);
  const size = ({ start, end }: GridRange) => (end.row - start.row + 1) * (end.col - start.col + 1);
  if (given.reduce((n, r) => n + size(r), 0) === area) return shown;
  const ranges = bands.flatMap(({ top, bottom, runs }) =>
    runs.map(([left, right]) => ({
      start: { row: top, col: left },
      end: { row: bottom, col: right },
    }))
  );
  return shownOf(shown.sheet, { ...selection, range: ranges[0]!, ranges });
}

/** The selection of a target when every cell shows, or its pieces. */
const piecesOr = (
  shown: { readonly kind: 'all' } | { readonly kind: 'pieces'; readonly selection: GridSelection },
  selection: GridSelection
): GridSelection => (shown.kind === 'pieces' ? shown.selection : selection);

/**
 * Why a format of the shown cells of a selection is refused, or null, for the snapshot: the refusal
 * that the command gives (`selectionFormatOps`), except `hidden-cells` and the refusal of an
 * outline, which the command gives when it runs. A selection of at most `MAX_FORMAT_NEW_CELLS`
 * cells has no such refusal, so no hidden line is read for it.
 */
export function shownFormatRefusal(
  pkg: XlsxPackage,
  partName: string | undefined,
  selection: GridSelection
): EditRefusal | null {
  if (unionCover(selectionRanges(selection)).area <= MAX_FORMAT_NEW_CELLS) return null;
  const shown = shownForFormat(pkg, partName, selection, false);
  if (shown.kind === 'refused') return shown.refusal.code === 'hidden-cells' ? null : shown.refusal;
  if (shown.kind !== 'parts') return formatRefusalOf(pkg, partName, piecesOr(shown, selection));
  const r = formatPartsRanges(shown.sheet, shown.parts);
  return 'refusal' in r ? r.refusal : null;
}

/**
 * Why a clear of the formats (`clearRefusal`) and a clear of the values (`clearValuesRefusal`) of
 * the shown cells of a selection are refused for their size, or null, for the snapshot: the
 * refusal that the command gives (`selectionClearOps`), except `hidden-cells`, which the command
 * gives when it runs. `session` is the connected session, which limits the ops of a command. A
 * selection of few cells has few parts, so no hidden line is read for it.
 */
export function shownClearRefusals(
  pkg: XlsxPackage,
  entry: RangeTarget['entry'],
  selection: GridSelection,
  session?: ClearSession | null
): { readonly clearRefusal: EditRefusal | null; readonly clearValuesRefusal: EditRefusal | null } {
  const both = (refusal: EditRefusal | null) => ({
    clearRefusal: refusal,
    clearValuesRefusal: refusal,
  });
  const part = xmlPartOf(pkg, entry.partName);
  const cells = selectionRanges(selection).reduce(
    (n, { start, end }) => n + (end.row - start.row + 1) * (end.col - start.col + 1),
    0
  );
  if (!part || cells <= MAX_RANGE_PIECES) return both(null);
  const sheet = sheetIndex(part);
  const shown = shownOf(sheet, selection);
  if (shown.kind === 'refused')
    return both(shown.refusal.code === 'hidden-cells' ? null : shown.refusal);
  if (shown.kind !== 'parts')
    return { ...both(null), clearRefusal: clearRefusalOf(part, piecesOr(shown, selection)) };
  return {
    clearRefusal: clearFormatsRefusalOf(sheet, shown.parts),
    clearValuesRefusal: clearValuesRefusalOf({ pkg, entry }, sheet, shown.parts, session),
  };
}

/**
 * The ops that clear the shown cells of the selection, or the refusal. The store checks the
 * `clear-too-large` limit of each range alone; several ranges count together here. `session` is the
 * connected session that takes the ops.
 */
export function selectionClearOps(
  target: RangeTarget,
  kind: ClearKind,
  session?: ClearSession | null
): ShownOps {
  const { pkg, entry } = target;
  const shown = shownIn(pkg, entry.partName, target.selection);
  if (shown.kind === 'refused') return shown;
  let r: ShownOps;
  if (shown.kind === 'parts') r = clearManyOps(target, shown.parts, kind, session);
  else {
    const selection = piecesOr(shown, target.selection);
    const formats = kind !== 'contents' && isMultiRange(selection);
    const part = formats ? xmlPartOf(pkg, entry.partName) : undefined;
    const over = part && clearRefusalOf(part, selection);
    if (over) return { refusal: over };
    const ops =
      shown.kind === 'pieces'
        ? clearPiecesOps(target, shown.sheet, selectionRanges(selection), kind)
        : rangeOps(selection, (ref) => clearOps(entry.name, ref, kind));
    r = { ops, skipped: shown.kind !== 'all' };
  }
  if ('refusal' in r) return r;
  const refusal = clearLockRefusal(target, shown, kind, r.ops, session);
  return refusal ? { refusal } : r;
}

/**
 * The ops that apply `patch` to the shown cells of the selection, in one transaction, or the
 * refusal. For several ranges, the new cells of every range count together.
 */
export function selectionFormatOps(target: RangeTarget, patch: FormatPatch): ShownOps {
  const { pkg, entry } = target;
  const outline = patch.borders?.edges === 'outline';
  const shown = shownForFormat(pkg, entry.partName, target.selection, outline);
  if (shown.kind === 'refused') return shown;
  // An outline goes around each selected range: around each piece of one that hidden lines split,
  // it would draw lines inside that range.
  if (outline && shown.kind !== 'all' && shown.split) return { refusal: { code: 'hidden-ranges' } };
  let refusal: EditRefusal | undefined;
  const opsOf = (ref: string) => {
    const r = formatOps(entry.name, ref, patch);
    if (!r.ok) refusal ??= refusalOf(r.rejection);
    return r.ok ? r.ops : [];
  };
  let ops: WorkbookOp[];
  if (shown.kind === 'parts') {
    const r = formatPartsRanges(shown.sheet, shown.parts);
    if ('refusal' in r) return r;
    ops = r.ranges.flatMap((range) => opsOf(rangeRef(range)));
  } else {
    const selection = piecesOr(shown, target.selection);
    if (isMultiRange(selection)) {
      const tooLarge = formatRefusalOf(pkg, entry.partName, selection);
      if (tooLarge) return { refusal: tooLarge };
    }
    ops = rangeOps(selection, opsOf);
  }
  return refusal ? { refusal } : { ops, skipped: shown.kind !== 'all' };
}
