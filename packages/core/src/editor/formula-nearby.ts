// A short column of inputs for an empty function call. The button names the
// exact A1 range. Only a press or Tab writes it, and only into the open draft. See
// __tests__/formula-nearby.test.ts for the stopping rules.
//
// SUM, AVERAGE, MIN, MAX and COUNT accept a reference to numbers (ECMA-376 Part 1,
// 18.17.7.306, 18.17.7.18, 18.17.7.212, 18.17.7.205, 18.17.7.52 and 18.17.2.3).
// The range becomes part of x:f (CT_CellFormula, 18.3.1.40) only after a commit.
// Read x:c (CT_Cell, 18.3.1.4), its type (ST_CellType, 18.18.11), and its stored x:v
// (18.3.1.96). Exclude x:f (CT_CellFormula, 18.3.1.40), including array outputs.
// Never infer a range across a hidden x:row or x:col (CT_Row, 18.3.1.73, CT_Col,
// 18.3.1.13), a merged cell (x:mergeCell, CT_MergeCell, 18.3.1.54), or a protected
// worksheet (x:sheetProtection, CT_SheetProtection, 18.3.1.85).

import {
  cellFormat,
  cellValue,
  formatCodeOf,
  isDateFormat,
  type NumberLocale,
} from '../cascade/index.ts';
import { isPercentFormat } from '../cascade/number-format/format.ts';
import type { GridPoint, GridRange } from '../contracts/index.ts';
import { mergedRanges } from '../layout/index.ts';
import {
  attr,
  cellKey,
  formatCellRef,
  readSheetProtection,
  sheetIndex,
  xmlPartOf,
} from '../store/index.ts';
import { arrayRangeCount } from '../store/store/cells.ts';
import type { CellEditing } from './cell-editing.ts';
import { resolvedFormatAt } from './editor-model.ts';
import type { EditTarget } from './editing-host.ts';
import type { Draft } from './formula-draft-history.ts';
import { isMultiRange } from './selection.ts';
import { hiddenLines } from './sheet-facts.ts';

type Source = Pick<EditTarget, 'pkg' | 'index' | 'entry'>;

/** A longer run has no offer. Never return a suffix that omits an earlier amount. */
const MAX_INPUTS = 64;

/** Only numbers above the cell. Neighboring columns can contain different units. */
export interface NearbyRange extends GridRange {
  readonly ref: string;
  readonly count: number;
}
// Use the format that the next edit would keep. An absent x:c takes its row or column
// format (CT_Row, 18.3.1.73 and CT_Col, 18.3.1.13). A present x:c uses its own x:xf
// (CT_Cell, 18.3.1.4 and CT_Xf, 18.8.45). See ECMA-376 Part 1 and the destination
// cases in __tests__/formula-nearby.test.ts.
function amountFormat(code: string): boolean {
  return !isDateFormat(code) && !isPercentFormat(code) && !/[;@]/.test(code);
}

export function nearbyNumbers(
  source: Source,
  at: GridPoint,
  locale: NumberLocale
): NearbyRange | null {
  const { pkg, index, entry } = source;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part || readSheetProtection(part.root)) return null;
  const sheet = sheetIndex(part);
  // The keyboard skips cells before a frozen band. A suggestion must skip them too.
  // See x:sheetView (CT_SheetView, 18.3.1.87), x:pane (CT_Pane, 18.3.1.66),
  // and the frozen origin cases in __tests__/hidden-entry.test.ts.
  const lines = hiddenLines(sheet);
  const { row, col } = at;
  if (lines.row(row) || lines.col(col)) return null;
  const owner = sheet.cells.get(cellKey(row, col));
  if (owner) {
    const read = cellValue(pkg, index, owner.el, true);
    if (read.formula || read.problem || read.value.kind !== 'empty') return null;
  }
  const { ranges: merges, dropped, overlapping } = mergedRanges(part.root);
  if (dropped || overlapping) return null;
  if (merges.length > 256 || arrayRangeCount(part).all) return null;

  let count = 0;
  let style: string | undefined;
  for (let i = 1; i <= MAX_INPUTS + 1; i++) {
    const r = row - i;
    if (r < 0) break;
    if (lines.row(r)) return null;
    const el = sheet.cells.get(cellKey(r, col))?.el;
    if (!el) break;
    const read = cellValue(pkg, index, el, true);
    if (read.formula || read.problem) return null;
    const { value } = read;
    if (value.kind === 'empty') break;
    // A plain label can start the line, but a number kept as text might belong in the total.
    if (value.kind === 'string' && value.text.length <= 256 && !/\p{Number}/u.test(value.text))
      break;
    if (value.kind !== 'number' || i > MAX_INPUTS) return null;
    const format = attr(el, 's');
    if (count === 0) style = format;
    else if (style !== format) return null;
    count++;
  }
  if (count < 2) return null;
  // Do not turn dates, elapsed time, percentages or hidden values into proposed amounts.
  // x:numFmt (CT_NumFmt), 18.8.30.
  const code = formatCodeOf(cellFormat(pkg, index, style).format, locale);
  if (!amountFormat(code)) return null;
  const target = resolvedFormatAt(pkg, index, entry.partName, at);
  if (!amountFormat(formatCodeOf(target, locale))) return null;
  const start = { row: row - count, col };
  const end = { row: row - 1, col };
  if (
    merges.some(
      (m) => m.firstRow <= row && m.firstCol <= col && m.lastRow >= start.row && m.lastCol >= col
    )
  )
    return null;
  return { start, end, count, ref: formatCellRef(start) + ':' + formatCellRef(end) };
}

/** Keep a single answer only while the empty call is open. A new package has new cell values. */
export class NearbyInputs {
  #last: {
    pkg: Source['pkg'];
    sheet: number;
    at: GridPoint;
    locale: NumberLocale;
    range: NearbyRange | null;
  } | null = null;

  clear(): void {
    this.#last = null;
  }

  forDraft(edits: CellEditing, draft: Draft): NearbyRange | null {
    if (
      draft.end !== draft.start ||
      !/^=(?:SUM|AVERAGE|MIN|MAX|COUNT)\(\)?$/i.test(draft.text) ||
      draft.end !== draft.text.indexOf('(') + 1
    ) {
      this.clear();
      return null;
    }
    const point = emptyOfferTarget(edits, draft);
    if (!point) return null;
    const { target, at } = point;
    const { pkg, sheet } = target;
    const locale = edits.host.locale();
    const last = this.#last;
    if (
      last &&
      last.pkg === pkg &&
      last.sheet === sheet &&
      last.at.row === at.row &&
      last.at.col === at.col &&
      last.locale === locale
    )
      return last.range;
    const range = nearbyNumbers(target, at, locale);
    this.#last = { pkg, sheet, at, locale, range };
    return range;
  }
}

/** Both suggestions need one cell and an uninterrupted edit on the same sheet. */
export function emptyOfferTarget(edits: CellEditing, draft: Draft) {
  if (
    edits.draft !== draft.text ||
    edits.visiting ||
    edits.composing ||
    edits.refusal ||
    edits.route?.waiting()
  )
    return null;
  const target = edits.target;
  const at = edits.cell;
  if (!target || !at) return null;
  const { selection } = target;
  const { start, end } = selection.range;
  if (
    isMultiRange(selection) ||
    start.row !== at.row ||
    end.row !== at.row ||
    start.col !== at.col ||
    end.col !== at.col
  )
    return null;
  return { target, at };
}
