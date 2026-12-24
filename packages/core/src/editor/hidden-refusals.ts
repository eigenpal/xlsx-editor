// The commands that cannot act on the shown cells alone (`shown-cells.ts`), and so are refused before
// they change anything: a delete of rows or columns removes each line between the first and the
// last one, and a merge keeps only the content of the top-left cell of its range (`x:mergeCells`,
// `CT_MergeCells`, ECMA-376 Part 1, 18.3.1.55). Both would remove hidden content with no sign in
// the grid. An insert removes nothing, so it runs. A typed entry is here too: it replaces the content of
// the active cell, which the user does not see when its row or column is hidden (`x:row/@hidden`,
// `CT_Row`, 18.3.1.73, and `x:col/@hidden`, `CT_Col`, 18.3.1.13), or when a merged range covers it.

import { isWholeSheet, structureOp } from '../automation/index.ts';
import { formatCellRef, sheetIndex, xmlPartOf, type StructuralOpName } from '../store/index.ts';
import { mergeAt, mergedRanges } from '../layout/panes.ts';
import type { EditRefusal } from './cell-input.ts';
import type { EditTarget } from './editing-host.ts';
import { isMultiRange } from './selection.ts';
import { cellShown, hiddenValueIn, shownRuns } from './shown-cells.ts';

/**
 * Why the selection of an insert or a delete of rows or columns refuses it, or null: it has several
 * ranges, it is the whole sheet, or a delete would remove a hidden row or column.
 */
export function structureSelectionRefusal(
  { pkg, entry, selection }: EditTarget,
  name: StructuralOpName
): EditRefusal | null {
  if (isMultiRange(selection)) return { code: 'multiple-ranges' };
  if (isWholeSheet(selection)) return { code: 'whole-sheet' };
  const part = xmlPartOf(pkg, entry.partName);
  const op = structureOp(entry.name, selection, name);
  if (!part || (op.op !== 'deleteRows' && op.op !== 'deleteColumns')) return null;
  const [first, last] = [op.start - 1, op.start + op.count - 2];
  const axis = op.op === 'deleteRows' ? 'row' : 'col';
  const run = shownRuns(sheetIndex(part), axis, first, last).next().value;
  return run && run.first === first && run.last === last ? null : { code: 'hidden-delete' };
}

/** The refusal of a merge that would remove the value of a hidden cell, or null. */
export function hiddenMergeRefusal({
  pkg,
  entry,
  selection,
}: Pick<EditTarget, 'pkg' | 'selection'> & {
  readonly entry: { readonly partName: string | undefined };
}): EditRefusal | null {
  const part = xmlPartOf(pkg, entry.partName);
  const at = part && hiddenValueIn(sheetIndex(part), selection.range);
  return at === undefined ? null : { code: 'hidden-merge', subject: at };
}

/**
 * Why a typed entry in the active cell is refused, or null: the grid does not show that cell. Every key,
 * input method, and formula bar entry opens its edit through this check. An open can still leave such
 * a cell active when the sheet shows none, and so can a selection by reference, an undo, a delete of
 * the row before it, or an edit that hides its row. A cell before a frozen band counts as shown, as
 * for a clear: it is only out of the window.
 *
 * A cell that a merged range covers does not show either: the content of the range is "always stored
 * in the top left cell" (`x:mergeCells`, `CT_MergeCells`, ECMA-376 Part 1, 18.3.1.55). Whole rows or
 * columns leave such a cell active when they show no cell that can take an entry (`shownSelection`).
 */
export function entryRefusal({
  pkg,
  entry,
  selection: { active },
}: Pick<EditTarget, 'pkg' | 'entry' | 'selection'>): EditRefusal | null {
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) return null;
  const sheet = sheetIndex(part);
  const m = mergeAt(mergedRanges(sheet.root), active.row, active.col);
  const covered = m !== undefined && (m.firstRow !== active.row || m.firstCol !== active.col);
  if (!covered && cellShown(sheet, active.row, active.col)) return null;
  return { code: 'hidden-entry', subject: formatCellRef(active) };
}
