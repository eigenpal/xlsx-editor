// The shown cells whose stored result can be out of date (design D3). A stored result is the
// `x:v` of a cell with an `x:f` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4), or of a cell in the
// `x:f/@ref` of an array formula or a data table, which has no `x:f` of its own
// (`CT_CellFormula`, 18.3.1.40). It can be out of date when `x:calcPr/@fullCalcOnLoad`
// (`CT_CalcPr`, 18.2.2) or `x:sheetCalcPr/@fullCalcOnLoad` (`CT_SheetCalcPr`, 18.3.1.79) asks
// for a calculation. Layout marks the cells with an `x:f`. This module adds the output cells of
// an array and gives the grid the ranges to mark, so the mark and the words agree.
//
// A formula with no `x:v` (18.3.1.96) has no result at all, as after its entry, so its cell looks
// empty. The grid adds a sign to the mark of that cell (`grid-surface.ts`). A stored empty string
// and a stored value that cannot be read are results in the file, so they get the mark only.

import type { GridRange } from '../contracts/index.ts';
import { cellValue, sheetStale } from '../cascade/index.ts';
import type { CellTextBox, SheetLayout } from '../layout/index.ts';
import { mergeAnchoredAt, mergeCoverage, mergedRanges } from '../layout/panes.ts';
import {
  cellKey,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type WorkbookIndex,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { arrayFormulaAt, arrayFormulaBounds } from '../store/store/cells.ts';

/** The cell, or the merged range, of a stored result that can be out of date or missing. */
export interface StaleCell extends GridRange {
  /** Whether the cell holds a formula and the file stores no result for it. */
  readonly noResult: boolean;
}

/**
 * Whether a cell with no `x:f` of its own shows a stored result of an array formula or a data
 * table that can be out of date.
 */
export const staleArrayOutput = (
  index: WorkbookIndex,
  part: XmlPart,
  row: number,
  col: number
): boolean => sheetStale(index, part.root) && arrayFormulaAt(part, row, col) !== undefined;

/**
 * `layout` with the array output of a stale sheet marked too, and the cell or the merged range
 * of each stale text box, once each. It reads the text boxes of the window, the merged ranges and
 * the `@ref` of each array master of the sheet. So its cost follows the visible cells and the
 * number of those ranges, never the number of cells in one. A box with no lines costs one read of
 * its cell. In a connected session (`connected`) no cell has `noResult`: the host can still send
 * its result.
 */
export function staleWindow(
  pkg: XlsxPackage,
  laid: SheetLayout,
  connected = false
): { readonly layout: SheetLayout; readonly stale: readonly StaleCell[] } {
  const index = workbookIndex(pkg);
  const part = xmlPartOf(pkg, index && sheetByName(index, laid.sheet)?.partName);
  if (!index || !part) return { layout: laid, stale: [] };
  const layout = sheetStale(index, part.root) ? withArrayOutput(part, laid) : laid;
  const merges = mergedRanges(part.root);
  const stale = new Map<number, StaleCell>();
  for (const pane of layout.panes)
    for (const box of pane.texts) {
      const key = cellKey(box.row, box.col);
      if (!box.stale || stale.has(key)) continue;
      const merge = mergeAnchoredAt(merges, box.row, box.col);
      stale.set(key, {
        start: { row: box.row, col: box.col },
        end: { row: merge?.lastRow ?? box.row, col: merge?.lastCol ?? box.col },
        noResult: !connected && storesNoResult(pkg, index, part, box),
      });
    }
  return { layout, stale: [...stale.values()] };
}

/**
 * Whether the stale `box` is of a formula cell with no stored result. Every such box has no lines,
 * but a box with no lines is not proof: an empty string in a cell that wraps its text
 * (`x:alignment/@wrapText`) has none, and neither has a stored value that cannot be read.
 */
function storesNoResult(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  part: XmlPart,
  box: CellTextBox
): boolean {
  if (box.text.lines.length > 0) return false;
  const entry = sheetIndex(part).cells.get(cellKey(box.row, box.col));
  if (!entry) return false;
  // A stored value that cannot be read is empty too, and has a problem.
  const { formula, value, problem } = cellValue(pkg, index, entry.el, true);
  return formula && value.kind === 'empty' && !problem;
}

function withArrayOutput(part: XmlPart, layout: SheetLayout): SheetLayout {
  let changed = false;
  const panes = layout.panes.map((pane) => {
    // Text from a cell outside the pane can show in it, so the area holds each text box.
    let { firstRow, firstCol, lastRow, lastCol } = pane.range;
    for (const { row, col } of pane.texts) {
      firstRow = Math.min(firstRow, row);
      firstCol = Math.min(firstCol, col);
      lastRow = Math.max(lastRow, row);
      lastCol = Math.max(lastCol, col);
    }
    const arrays = arrayFormulaBounds(part, { firstRow, firstCol, lastRow, lastCol });
    if (arrays.length === 0) return pane;
    changed = true;
    const inArray = mergeCoverage(arrays);
    const texts = pane.texts.map((box) =>
      !box.stale && inArray(box.row, box.col) ? { ...box, stale: true } : box
    );
    return { ...pane, texts };
  });
  return changed ? { ...layout, panes } : layout;
}
