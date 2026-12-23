// The records of a table or a worksheet filter that have no height (change `workbook-table-editing`, task 2.3).
//
// `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73) is not the only way to hide a row. The
// same element has `@ht`, "Row height measured in point size", and a row without it takes the
// `@defaultRowHeight` of the sheet when that height is custom (`x:sheetFormatPr/@customHeight`,
// `CT_SheetFormatPr`, 18.3.1.81). At a height of 0 the user does not see the record. No filter
// changes a height, so no filter can show the record: the readers of a table and of a worksheet
// filter name it (`filter.ts`, `worksheet-filter.ts`) and do not count it as one that a filter can
// show (`filter-show.ts`). A sort of a worksheet filter must not move it without a question.
//
// The grid draws no line for a height that rounds down to 0 pixels. The rule here is a height
// under one point. `x:sheetFormatPr/@zeroHeight` is not read: the grid shows such rows.

import { attr, boolAttr, child } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { readBoolean } from '../workbook/table-definition.ts';

const MAX_HEIGHT = 409;

/** The height `name` of `el` in points, or undefined when it has none that reads. */
function heightOf(el: Element | undefined, name: string): number | undefined {
  const raw = attr(el, name);
  if (raw === undefined || raw.length === 0 || raw.length > 32) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) && n >= 0 && n <= MAX_HEIGHT ? n : undefined;
}

/** Whether `x:row/@hidden` of a row is true. */
export const isHiddenRow = (row: Element): boolean => readBoolean(attr(row, 'hidden')) === true;

/**
 * For the worksheet `root`: whether a row has a height of 0, whatever its hidden flag. A row with
 * no `x:row` (undefined) has the default height.
 */
export function zeroHeights(root: Element): (row: Element | undefined) => boolean {
  const format = child(root, 'x:sheetFormatPr');
  const usual = boolAttr(format, 'customHeight') ? heightOf(format, 'defaultRowHeight') : undefined;
  return (row) => (heightOf(row, 'ht') ?? usual ?? MAX_HEIGHT) < 1;
}
