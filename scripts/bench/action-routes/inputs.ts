// The cells, the stored values and the setup edits of the route checks' generated inputs
// (`workbooks.ts`). A setup edit is one plain object: the edit, its target cell, the value that
// it writes and the cell that it selects afterwards. The page performs exactly that object
// (`page/probe.ts`), the runner checks its effect in the saved bytes (`verdict.ts`,
// `setupFault`), and the input digest holds every field of it (`setupToken`), so a changed
// value, target or return selection is a changed input.

import type { CellPoint, Setup, SetupEdit } from './page/probe.ts';

/** The sheet of the generated workbook. */
export const ROUTE_SHEET = 'Routes';

/** The cell that the format checks change: A1, 0-based. */
export const FORMAT_TARGET = { ref: 'A1', row: 0, col: 0 } as const satisfies CellPoint;

/** The unlocked cell that the history setup edits: B1, 0-based. */
export const UNLOCKED_TARGET = { ref: 'B1', row: 0, col: 1 } as const satisfies CellPoint;

/** The stored values of A1, B1 and A2 before any edit. */
export const A1_VALUE = 41;
export const B1_VALUE = 7;
export const A2_VALUE = 2;

/** Every cell of the generated worksheet. */
export const ROUTE_CELLS = ['A1', 'B1', 'A2'] as const;

/** The value that the history setup writes in B1. It differs from `B1_VALUE`. */
export const SETUP_VALUE = 7123;

/** The setup edits, by ID. */
export const SETUP_EDITS: Readonly<Record<Setup, SetupEdit>> = {
  // Bold on the locked cell A1, for the history checks of the unprotected states.
  'bold-a1': {
    id: 'bold-a1',
    kind: 'toggle-bold',
    target: FORMAT_TARGET,
    value: null,
    returnTo: FORMAT_TARGET,
  },
  // A new value in the unlocked cell B1, for the history checks of the protected state.
  'value-b1': {
    id: 'value-b1',
    kind: 'enter-value',
    target: UNLOCKED_TARGET,
    value: String(SETUP_VALUE),
    returnTo: FORMAT_TARGET,
  },
};

/** Every field of a setup edit, in a fixed order, for the input digest. `-` for no setup. */
export function setupToken(edit: SetupEdit | null): string {
  if (!edit) return '-';
  const at = (p: CellPoint): string => `${p.ref}@${p.row},${p.col}`;
  return [edit.id, edit.kind, at(edit.target), edit.value ?? '-', at(edit.returnTo)].join('|');
}
