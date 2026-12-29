// Why the active cell opens no editor: a commit there could never apply, or would change what the
// user does not see. `CellEditing.begin` asks these rules in order, and refuses with the first
// reason. `CellEditing.opens` gives the answer of `begin` before a key or a press acts, so the cue
// of the arrow keys (`formula-cue.ts`) names no pick that the cell then refuses.

import {
  cellChildBlocker,
  clearRangeBlocker,
  formatCellRef,
  protectionRefusal,
  type Element,
  type XmlPart,
} from '../store/index.ts';
import { refusalOf, type EditRefusal } from './cell-input.ts';
import type { EditTarget } from './editing-host.ts';
import { entryRefusal } from './hidden-refusals.ts';

/** The refusal of a hidden cell (`x:row/@hidden`, 18.3.1.73) or a locked one, or null. */
export function accessRefusal(target: EditTarget): EditRefusal | null {
  // The user does not see the value that an entry in a hidden cell would replace.
  const unseen = entryRefusal(target);
  if (unseen) return unseen;
  // A locked cell of a protected sheet (`x:sheetProtection`, `CT_SheetProtection`, ECMA-376
  // Part 1, 18.3.1.85) opens no editor: the commit could never apply.
  const locked = protectionRefusal(target.pkg, {
    op: 'setCellValue',
    sheet: target.entry.name,
    ref: formatCellRef(target.selection.active),
    value: { type: 'empty' },
  });
  // The active cell can be outside the window. Name it in the refusal.
  return locked && { ...refusalOf(locked), subject: formatCellRef(target.selection.active) };
}

/** The refusal of the content of the active cell, or null. `stored` is its `x:c` in `part`. */
export function contentRefusal(
  { entry: { name }, selection: { active } }: EditTarget,
  part: XmlPart,
  stored: Element | undefined
): EditRefusal | null {
  // A cell can hold content that no edit can keep or replace (`cellChildBlocker`).
  const blocked = stored && cellChildBlocker(name, formatCellRef(active), stored);
  if (blocked) return refusalOf(blocked);
  // No write can change some cells of a formula range (`clearRangeBlocker`): a cell of an array
  // or data table range, or a shared master that cannot unshare. A child formula that would move
  // out of the grid is checked only at the commit.
  const { row, col } = active;
  const range = clearRangeBlocker(part, name, [row, col, row, col]);
  return range ? refusalOf(range) : null;
}
