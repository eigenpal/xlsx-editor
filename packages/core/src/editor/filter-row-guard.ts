// The next row edit of a filtered list while a formula that was cleared for a new record is missing
// (`filter-row-notices.ts`). The store checks the formulas that a workbook holds, so it cannot see
// that the missing one would leave out a second new record, or that it named the deleted one. The
// file does not show it either. So the editor refuses the edit, and the workbook stays as it is.
//
// - A new record (`x:autoFilter/@ref`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) waits until each
//   cleared cell holds something. The store then checks the formula that the user entered. A row
//   below the last record waits when a cleared cell is lower on the same sheet: only such a formula
//   can end at the last record and refuse that row.
// - A deleted record waits for the same cells, also before the new row is in.
// - The first new record waits when the row cannot take a value that a cleared formula needs
//   (`filter-row-target.ts`). The refusal asks for the formula in its cell again.
// - A new record of another list waits also before the first one, because the cleared formula can
//   take the amounts of that list too.
//
// Each other row edit moves records and drops none, so it goes on. An undo and a redo do too: they bring back
// a workbook that the store accepted. The user can end the wait with a formula or a value in the
// cell, or with an undo of the clear. A close of the notice does not end it, and the refusal shows
// the notice again. The steps are not in a file, so a workbook that is opened again has no wait.
//
// Work: the emptied cells of the steps, and the filter of the sheet that the edit names. With no
// steps, nothing is read.

import type { WorkbookDocumentStore, WorkbookOp } from '../store/index.ts';
import type { EditRefusal } from './cell-input.ts';
import { editsRecord } from './filter-row-edits.ts';
import type { Waiting } from './filter-row-model.ts';
import { waitingSteps } from './filter-row-notices.ts';

/** Whether a new row at the 0-based row `at` must wait for the empty cells of the steps. */
function insertWaits({ inserted, isOwnList, range, empty }: Waiting, at: number): boolean {
  // The steps ask for this row. In another list, the store cannot check the formula that is gone.
  if (!inserted && isOwnList) return false;
  if (at > range[2]) return inserted && empty.some(({ row }) => row !== undefined && row >= at);
  return at > range[0];
}

/** Why a row edit must wait for a formula that was cleared for a new record, or null. */
export function missingFormulaRefusal(
  store: WorkbookDocumentStore,
  ops: readonly WorkbookOp[]
): EditRefusal | null {
  const [op] = ops;
  if (op?.op !== 'insertRows' && op?.op !== 'deleteRows') return null;
  const at = op.start - 1;
  const waiting = waitingSteps(store, op.sheet, at);
  if (!waiting) return null;
  const { range, empty, blocked, reopen } = waiting;
  const [header, , last] = range;
  const isInsert = op.op === 'insertRows';
  if (blocked && isInsert && at > header && at <= last + 1) {
    reopen();
    return blocked;
  }
  // A delete of the header row has its own refusal.
  const edit = { axis: 'rows', kind: 'delete', at, count: op.count } as const;
  const waits = isInsert ? insertWaits(waiting, at) : at > header && editsRecord(edit, range);
  if (!waits) return null;
  reopen();
  const { name } = empty[0]!;
  return {
    code: 'filter-formula-missing',
    detail: `${name} was cleared for a new record and is empty`,
    about: { kind: 'cell', name },
  };
}
