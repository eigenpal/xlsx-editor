// In an empty cell, show a possible continuation of the two formulas just above it.
// Only the user can insert the suggestion. No result participates in the match.
//
// ECMA-376 Part 1, x:c (CT_Cell, 18.3.1.4), x:f (CT_CellFormula, 18.3.1.40),
// ST_CellFormulaType (18.18.6), x:v (ST_Xstring, 18.3.1.96) and ST_CellType
// (18.18.11). Move A1 references (18.17.2.3.1), keeping fixed rows and columns.
// The standard specifies the operators (18.17.2.2). See __tests__/formula-column.test.ts
// for the limits on offering a formula.

import {
  cellFormat,
  cellValue,
  formatCodeOf,
  isDateFormat,
  type NumberLocale,
} from '../cascade/index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { mergedRanges } from '../layout/index.ts';
import {
  attr,
  cellKey,
  child,
  moveFormula,
  readFormulaInput,
  readSheetProtection,
  sheetIndex,
  tokenizeFormula,
  xmlPartOf,
  type Element,
} from '../store/index.ts';
import { arrayRangeCount } from '../store/store/cells.ts';
import type { CellEditing } from './cell-editing.ts';
import { resolvedFormatAt } from './editor-model.ts';
import type { Draft } from './formula-draft-history.ts';
import { emptyOfferTarget, nearbyNumbers, type NearbyRange } from './formula-nearby.ts';
import type { EditTarget } from './editing-host.ts';
import { hiddenLines } from './sheet-facts.ts';

type Source = Pick<EditTarget, 'pkg' | 'index' | 'entry'>;
const LIMIT = 64;

/** Only a regular, short formula. Do not read or copy its stored result. */
function moved(cell: Element | undefined, rows: number): string | null {
  if (!cell) return null;
  const f = child(cell, 'x:f');
  if (!f || (attr(f, 't') ?? 'normal') !== 'normal' || f.children.length !== 1) return null;
  const node = f.children[0]!;
  if (node.type !== 'text' || node.value.length > LIMIT) return null;
  const copy = moveFormula(node.value, { rows, cols: 0 });
  return copy.ok && copy.text.length <= LIMIT ? copy.text : null;
}

/**
 * Read only two formulas and the inputs of this short expression. The inputs must be
 * ordinary numbers in visible cells to the left. A fixed rate can sit above the data.
 * Never carry a name, text, a call or a link from the workbook into this offer.
 */
export function formulaBelow(
  { pkg, index, entry }: Source,
  { row, col }: GridPoint,
  locale: NumberLocale
): string | null {
  if (row < 2 || col < 1) return null;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) return null;
  const sheet = sheetIndex(part);
  const cellAt = (r: number, c: number) => sheet.cells.get(cellKey(r, c))?.el;
  const formula = moved(cellAt(row - 1, col), 1);
  if (!formula || moved(cellAt(row - 2, col), 2) !== formula) return null;
  const tokens = tokenizeFormula(formula);
  if (!tokens.ok || !readFormulaInput(formula).ok) return null;
  // x:sheetProtection (CT_SheetProtection, 18.3.1.85), x:mergeCell (CT_MergeCell,
  // 18.3.1.54), x:row (CT_Row, 18.3.1.73), x:col (CT_Col, 18.3.1.13).
  if (readSheetProtection(part.root) || arrayRangeCount(part).all) return null;
  const { ranges, dropped, overlapping } = mergedRanges(part.root);
  if (dropped || overlapping || ranges.length > 256) return null;
  const lines = hiddenLines(sheet);
  const blocked = (r: number, c: number) =>
    lines.row(r) ||
    lines.col(c) ||
    ranges.some((m) => m.firstRow <= r && r <= m.lastRow && m.firstCol <= c && c <= m.lastCol);
  for (let i = 0; i < 3; i++) if (blocked(row - i, col)) return null;
  const cell = cellAt(row, col);
  if (cell) {
    const value = cellValue(pkg, index, cell, true);
    if (value.formula || value.problem || value.value.kind !== 'empty') return null;
  }
  // A date or a format with a hidden section is not an amount (x:numFmt, CT_NumFmt, 18.8.30).
  const usable = (code: string) => !isDateFormat(code) && !/[;@]/.test(code);
  // An absent x:c can inherit its row or column format. Check its x:xf as well
  // (ECMA-376 Part 1, CT_Xf, 18.8.45). See __tests__/formula-column.test.ts.
  const target = resolvedFormatAt(pkg, index, entry.partName, { row, col });
  if (!usable(formatCodeOf(target, locale))) return null;
  let sameRow = false;
  const checked = new Set<number>();
  for (const token of tokens.tokens) {
    if (token.kind === 'open' || token.kind === 'close') continue;
    if (token.kind === 'operator' && /^[+*\/-]$/.test(token.text)) continue;
    if (token.kind !== 'reference' || token.sheet || token.shape !== 'cell') return null;
    const { row: r, col: c } = token.from;
    if (!r || !c || c.index >= col) return null;
    if (r.absolute) {
      if (r.index >= row - 2) return null;
    } else {
      if (r.index !== row) return null;
      sameRow = true;
    }
    const key = cellKey(r.index, c.index);
    if (checked.has(key)) continue;
    checked.add(key);
    let style: string | undefined;
    for (let i = 0; i < (r.absolute ? 1 : 3); i++) {
      const input = cellAt(r.index - i, c.index);
      if (!input || blocked(r.index - i, c.index) || (attr(input, 't') ?? 'n') !== 'n') return null;
      const read = cellValue(pkg, index, input, true);
      if (read.formula || read.problem || read.value.kind !== 'number') return null;
      if (i === 0) {
        style = attr(input, 's');
        if (!usable(formatCodeOf(cellFormat(pkg, index, style).format, locale))) return null;
      } else if (attr(input, 's') !== style) return null;
    }
  }
  return sameRow && checked.size >= 2 ? '=' + formula : null;
}

// A formula has precedence. For plain numbers offer SUM (ECMA-376 Part 1,
// 18.17.7.306) over the exact range the user can inspect, without calculating
// a result. See __tests__/formula-nearby.test.ts for the choice after `=`.
type ColumnChoice = string | NearbyRange;

/** A suggestion belongs only to the current edit, package and worksheet. */
export class ColumnPattern {
  #last: {
    pkg: Source['pkg'];
    sheet: number;
    at: GridPoint;
    locale: NumberLocale;
    formula: ColumnChoice | null;
  } | null = null;
  #hidden = false;

  clear(): void {
    this.#last = null;
    this.#hidden = false;
  }

  dismiss(): void {
    this.#hidden = true;
  }

  forDraft(edits: CellEditing, draft: Draft): ColumnChoice | null {
    if (draft.text !== '=') {
      this.clear();
      return null;
    }
    if (this.#hidden || draft.end !== 1 || draft.start !== 1) return null;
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
      return last.formula;
    const formula =
      formulaBelow(target, at, locale) ?? (at.row >= 2 ? nearbyNumbers(target, at, locale) : null);
    this.#last = { pkg, sheet, at, locale, formula };
    return formula;
  }
}
