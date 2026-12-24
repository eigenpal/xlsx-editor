// The keys that end a typed entry, after an entry that the editor refused before a cell editor
// opened (`cellRefusal`, `contentRefusal`): Enter, Shift+Enter, Tab, and Shift+Tab. A user types a
// value and one of these keys without a look at the grid between them. When the entry is refused
// and the key still moves, the next value goes into a cell that the user did not choose, and
// replaces what it holds. So these keys leave the active cell and the message as they are. The user
// goes on with a key that only moves (an arrow, Page Up or Page Down, Home, End), a press, or a
// reference. With no typed text, the keys move as before, so they still step through a form with
// locked labels, or past a formula range. The standard states no keys, so this is a rule of the
// editor.

import {
  cellChildBlocker,
  cellKey,
  clearRangeBlocker,
  formatCellRef,
  protectionRefusal,
  sheetIndex,
  xmlPartOf,
  type CellEntry,
  type XmlPart,
} from '../store/index.ts';
import { refusalOf, type EditRefusal, type EditResult } from './cell-input.ts';
import type { EditTarget } from './editing-host.ts';
import { entryRefusal } from './hidden-refusals.ts';

/** What the rule reads and calls on the cell editing (`cell-editing.ts`). */
interface HeldEdits {
  /** The refusal of the entry, also while the refusal of a save shows in its place. */
  readonly held: EditRefusal | null;
  readonly target: EditTarget | null;
  /** With `holds`, the refusal keeps Enter and Tab in the cell. */
  refuse(refusal: EditRefusal, by: 'commit', holds: boolean): EditResult;
}

/** The active cell that an entry would write. */
type EntryTarget = Pick<EditTarget, 'pkg' | 'entry' | 'selection'>;

/**
 * Why the active cell takes no typed entry, whatever it holds, or null. No cell editor opens on
 * such a cell, because the commit could never apply. The checks, in order:
 * - the grid does not show the cell (`entryRefusal`);
 * - a protected sheet locks it (`x:sheetProtection/@sheet`, `CT_SheetProtection`, ECMA-376 Part 1,
 *   18.3.1.85, and `x:protection/@locked`, `CT_CellProtection`, 18.8.33).
 *
 * `contentRefusal` has the checks that come after these.
 */
export function cellRefusal(target: EntryTarget): EditRefusal | null {
  const unseen = entryRefusal(target);
  if (unseen) return unseen;
  const locked = protectionRefusal(target.pkg, {
    op: 'setCellValue',
    sheet: target.entry.name,
    ref: formatCellRef(target.selection.active),
    value: { type: 'empty' },
  });
  // The message names the cell, which can be out of the window after a scroll.
  return locked && { ...refusalOf(locked), subject: formatCellRef(target.selection.active) };
}

/**
 * Why the content of the active cell takes no typed entry, or null. `part` is the part of the
 * sheet, and `present` is the entry of the cell in its index, if any. The checks, in order:
 * - it holds content that no edit can keep or replace (`cellChildBlocker`);
 * - it is in a formula range that no write can change (`clearRangeBlocker`): a cell of an array or
 *   data table range, or a shared master that cannot unshare (`x:f/@t` and `@ref`, `CT_CellFormula`,
 *   18.3.1.40). A child formula that would move out of the grid is checked only at the commit.
 */
export function contentRefusal(
  { entry, selection: { active } }: EntryTarget,
  part: XmlPart,
  present: CellEntry | undefined
): EditRefusal | null {
  const { row, col } = active;
  const blocked =
    (present && cellChildBlocker(entry.name, formatCellRef(active), present.el)) ??
    clearRangeBlocker(part, entry.name, [row, col, row, col]);
  return blocked ? refusalOf(blocked) : null;
}

/**
 * The refusal of a key that ends a typed entry, or null when the key can act. The refusal of the
 * entry must still hold: a new selection, a command that applies, another refused command, and
 * `dismissRefusal` clear it. A save does not, written or refused: a host can save between two keys
 * with no act of the user, who still types the values that were refused. The cell must still take no
 * entry, as an edit can show its row again or remove its formula range. The refusal is the one of
 * the entry, and it is announced again, so the key is not silent. Repeated keys announce it once,
 * while the live region still holds it: other words there, as after Escape, end the repeat.
 */
export function heldEntry(edits: HeldEdits): EditResult | null {
  const { held, target } = edits;
  if (!held || !target) return null;
  const part = xmlPartOf(target.pkg, target.entry.partName);
  const { row, col } = target.selection.active;
  const refused =
    cellRefusal(target) ??
    (part && contentRefusal(target, part, sheetIndex(part).cells.get(cellKey(row, col))));
  return refused ? edits.refuse(refused, 'commit', true) : null;
}
