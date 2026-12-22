// The text of one connected cell for a host label outside the grid, such as a total in a page
// header. It uses the number format of the cell (`x:xf/@numFmtId`, `CT_Xf`, and
// `x:numFmt/@formatCode`, `CT_NumFmt`; ECMA-376 Part 1, 18.8.45, 18.8.30 and 18.8.31) through
// `shownText`, as layout and the announcement do. Only the shown text changes: the stored `x:v`
// (18.3.1.96), the result and the formula keep their full precision.
//
// The cost is one indexed cell. So a label does not apply a conditional formatting rule, which
// can read a whole range, and it does not fit a `General` number to a column width.

import {
  cellFormat,
  cellValue,
  displayValue,
  formatValue,
  shownText,
  type CellValue,
  type NumberLocale,
} from '../cascade/index.ts';
import {
  attr,
  cellKey,
  inheritedFormat,
  sheetIndex,
  xmlPartOf,
  type Element,
} from '../store/index.ts';
import { scalar } from './connected-values.ts';
import type { ConnectionCell } from './connection/types.ts';
import type { EditTarget } from './editing-host.ts';

type Source = Pick<EditTarget, 'pkg' | 'index' | 'entry'>;

/**
 * The value of `cell`, or undefined when only its text is known. A host can send its own display
 * text without a type, and the appearance of a text never proves a number: an identifier can
 * look like one. A stored cell has no type either. Its value comes from the workbook, whose
 * `x:c/@t` (`ST_CellType`, 18.18.11) gives the type, when that value has the same plain text.
 */
function valueOf(
  { pkg, index }: Source,
  cell: ConnectionCell,
  el: Element | undefined
): CellValue | undefined {
  if (cell.state === 'current') return cell.valueKind ? scalar(cell) : undefined;
  if (cell.state !== 'stored' || !el) return undefined;
  const { value } = cellValue(pkg, index, el, false);
  const plain =
    value.kind === 'number'
      ? String(value.value)
      : value.kind === 'string'
        ? value.text
        : value.kind === 'date'
          ? value.iso
          : undefined;
  return plain === cell.text ? value : undefined;
}

/**
 * The text of `cell` in its cell format, or its own text when its type is not known. The caller
 * decides first whether the cell can be shown: this text says nothing about its state.
 */
export function connectedText(source: Source, cell: ConnectionCell, locale: NumberLocale): string {
  const { pkg, index, entry } = source;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) return cell.text;
  const sheet = sheetIndex(part);
  const el = sheet.cells.get(cellKey(cell.row, cell.col))?.el;
  const value = valueOf(source, cell, el);
  if (!value) return cell.text;
  // A cell with no `x:c` element takes the format of its row or column, as in the grid.
  const s = el ? attr(el, 's') : String(inheritedFormat(sheet, cell.row, cell.col));
  const { format } = cellFormat(pkg, index, s);
  const options = { locale, date1904: index.date1904 };
  // The grid fills the cell with `#` for a number that its date format cannot show. A label has
  // no width to fill, so it shows the number.
  if (value.kind === 'number') {
    const { text, fill } = displayValue(value, format, options);
    return !text && fill?.char === '#' ? formatValue(value.value, 'General', options).text : text;
  }
  return shownText(value, format, options);
}
