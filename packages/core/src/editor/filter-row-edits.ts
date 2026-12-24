// The ops that move the rows of a filtered list (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1,
// 18.3.1.2), for the notices about its new rows (`filter-row-notices.ts`).

import type { StoreChange } from '../store/index.ts';
import type { AxisEdit } from '../store/structure/axis.ts';
import type { TableRange } from '../store/workbook/table-types.ts';

/** The row or column edit of an op, or undefined. */
export function axisEditOf(
  op: StoreChange['ops'][number]
): (AxisEdit & { sheet: string }) | undefined {
  if (
    op.op !== 'insertRows' &&
    op.op !== 'deleteRows' &&
    op.op !== 'insertColumns' &&
    op.op !== 'deleteColumns'
  )
    return undefined;
  return {
    sheet: op.sheet,
    axis: op.op.endsWith('Rows') ? 'rows' : 'cols',
    kind: op.op.startsWith('insert') ? 'insert' : 'delete',
    at: op.start - 1,
    count: op.count,
  };
}

/** Whether an op changes the names of the sheets in a formula. */
export const renames = (
  op: StoreChange['ops'][number]
): op is Extract<StoreChange['ops'][number], { op: 'renameSheet' | 'deleteSheet' }> =>
  op.op === 'renameSheet' || op.op === 'deleteSheet';

export const movesCells = (op: StoreChange['ops'][number]): boolean =>
  renames(op) || !!axisEditOf(op);

/** Whether a row edit adds or deletes a record of the filter `range`, or a row directly below it. */
export const editsRecord = (
  { axis, kind, at, count }: AxisEdit,
  [header, , last]: TableRange
): boolean =>
  axis === 'rows' &&
  (kind === 'insert' ? at > header && at <= last + 1 : at <= last && at + count - 1 > header);
