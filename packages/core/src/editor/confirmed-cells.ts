// What the confirmed copy of a connected workbook holds, for the notice of the edits without a
// confirmed value (`connected-outcomes.ts`): a refused value that its cell holds already is not
// lost, and a refused clear misses only the cells that still hold content.
//
// The compare reads the value alone. A connected edit carries cell values and never a cell format:
// the session refuses a command with a format before it sends it. So an equal value is the whole
// intent, and the cell shows it in the format that it keeps.
//
// ECMA-376 Part 1: `x:c` (`CT_Cell`, 18.3.1.4), `x:c/@t` (`ST_CellType`, 18.18.11) and `x:f`
// (`CT_CellFormula`, 18.3.1.40). A cell with a formula never holds an entered value, also when its
// result is equal.

import { cellValue } from '../cascade/index.ts';
import { readFormulaInput } from '../store/formula/format.ts';
import { formulaScope } from '../store/formula/references.ts';
import {
  attr,
  cellKey,
  cellMayHoldFormula,
  child,
  decodeXstring,
  indexedCellRows,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type CellInput,
  type RangeBox,
  type XlsxPackage,
} from '../store/index.ts';
import { textOf } from '../store/package/query.ts';
import type { Element } from '../store/package/tree.ts';
import { clearsValue } from '../store/store/clear-range.ts';

/** The confirmed cells of one state of the workbook. */
export interface ConfirmedCells {
  /** Whether the cell at `key` (`cellKey`) of `sheet` holds `input` already. */
  holds(sheet: string, key: number, input: CellInput): boolean;
  /** The cells of `box` with content that a clear removes. It walks only cells that exist. */
  filled(sheet: string, box: RangeBox): Iterable<number>;
}

export function confirmedCells(pkg: XlsxPackage): ConfirmedCells {
  const index = workbookIndex(pkg);
  const partOf = (sheet: string) => index && xmlPartOf(pkg, sheetByName(index, sheet)?.partName);
  const equal = (el: Element, input: CellInput): boolean => {
    if (input.type === 'empty') return !clearsValue(el);
    if (input.type === 'formula') {
      const f = child(el, 'x:f');
      // A shared, array or data table formula holds more than its text.
      if (!f || (attr(f, 't') ?? 'normal') !== 'normal') return false;
      const read = readFormulaInput(input.text, formulaScope(pkg));
      return read.ok && read.text === decodeXstring(textOf(f));
    }
    if (!index || cellMayHoldFormula(el)) return false;
    const { value } = cellValue(pkg, index, el, false);
    switch (input.type) {
      case 'number':
        return value.kind === 'number' && value.value === input.value;
      case 'boolean':
        return value.kind === 'boolean' && value.value === input.value;
      case 'date':
        return value.kind === 'date' && value.iso === input.iso;
      case 'string':
        // Rich text keeps formats of its own, which the entered text replaces.
        return value.kind === 'string' && value.text === input.value && !value.runs;
    }
  };
  return {
    holds(sheet, key, input) {
      const part = partOf(sheet);
      const el = part && sheetIndex(part).cells.get(key)?.el;
      return el ? equal(el, input) : !!part && input.type === 'empty';
    },
    *filled(sheet, [top, left, bottom, right]) {
      const part = partOf(sheet);
      if (!part) return;
      for (const row of indexedCellRows(sheetIndex(part), top, bottom) ?? [])
        for (const { row: r, col, el } of row)
          if (col >= left && col <= right && clearsValue(el)) yield cellKey(r, col);
    },
  };
}
