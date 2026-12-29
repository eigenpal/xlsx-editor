// The active cell of a selection that starts on a cell that the grid does not show, DOM-free: a
// line before a frozen band, and for whole rows, whole columns, or the whole sheet, a hidden row
// or column (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73, and `x:col/@hidden`, `CT_Col`,
// 18.3.1.13). The standard gives no rule for it, so these are rules of the editor.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { isWholeSheet, selectionBand } from '../automation/structure-commands.ts';
import { cycleInRange } from './range-cycle.ts';
import { inRange, mergeAt, samePoint, shownCell, type Merges } from './selection.ts';
import type { HiddenLines } from './sheet-facts.ts';
import type { ShownPlace } from './shown-cells.ts';

/**
 * A selection whose active cell lies before a frozen band, such as a selection of whole columns
 * or of the whole sheet, takes the first cell of its range that can show as its active cell. The
 * anchor and the focus (`focus`, or the active cell when it is undefined) move with it when they
 * were at the active cell. A selection stays as it is when its range holds no such cell, or when
 * a merged range covers that cell and does not start at it: only the first cell of a merged range
 * takes a value (quick reference, `x:mergeCell`).
 *
 * With `place`, the active cell of whole rows, whole columns, or the whole sheet also leaves a
 * hidden row or column in the same way: a heading press names no cell. When a merged range covers
 * the cell that shows, `entryCell` takes the entry, so no value goes under a merged range. Any
 * other selection keeps the cell that the caller named, and a typed entry in a hidden one is
 * refused (`entryRefusal`).
 */
export function shownSelection(
  selection: GridSelection,
  focus: GridPoint | undefined,
  hidden: HiddenLines,
  merges: Merges = [],
  place?: ShownPlace
): { selection: GridSelection; focus: GridPoint } {
  const s = selection;
  const afterBand = shownCell(s.active, hidden);
  const wide = place && (selectionBand(s) !== null || isWholeSheet(s));
  const active = (wide && place(afterBand, s.range)) || afterBand;
  const stays = { selection, focus: focus ?? s.active };
  if (!inRange(s.range, active)) return stays;
  const m = coveredBy(merges, active);
  if (m) {
    // A cell that only the frozen band moved keeps the rule above, unless a merged range covers it.
    const byBand =
      samePoint(active, afterBand) &&
      !samePoint(afterBand, s.active) &&
      !coveredBy(merges, s.active);
    // Only the active cell moves. The anchor keeps the row or column that the user selected, so an
    // extension of the band starts there, and an active cell that it leaves is placed again.
    const entry = wide && !byBand ? entryCell(s, active, m, hidden, merges) : undefined;
    return entry ? { selection: { ...s, active: entry }, focus: stays.focus } : stays;
  }
  if (samePoint(active, s.active)) return stays;
  const at = (p: GridPoint) => (samePoint(p, s.active) ? active : p);
  return { selection: { ...s, active, anchor: at(s.anchor) }, focus: at(stays.focus) };
}

/** The merged range that covers a cell and does not start at it, if any. */
function coveredBy(merges: Merges, p: GridPoint): Merges[number] | undefined {
  const m = mergeAt(merges, p);
  return m && (m.firstRow !== p.row || m.firstCol !== p.col) ? m : undefined;
}

/**
 * The cell of whole rows or columns that takes an entry at `at`, which the merged range `m` covers.
 * It is the top-left cell of `m`, which holds its content, also in a hidden row or column
 * (`x:mergeCells`, `CT_MergeCells`, ECMA-376 Part 1, 18.3.1.55). Whole rows and columns do not grow
 * over merged ranges, so that cell can be outside them. Then it is the next stop of Tab in whole
 * rows, and of Enter in whole columns (`cycleInRange`). Undefined when no such cell shows: the
 * covered cell then stays active, and a typed entry in it is refused (`entryRefusal`).
 */
function entryCell(
  s: GridSelection,
  at: GridPoint,
  m: Merges[number],
  hidden: HiddenLines,
  merges: Merges
): GridPoint | undefined {
  const first = { row: m.firstRow, col: m.firstCol };
  if (inRange(s.range, first)) return first;
  return cycleInRange(s.range, at, selectionBand(s) === 'rows', 1, hidden, merges)?.at;
}
