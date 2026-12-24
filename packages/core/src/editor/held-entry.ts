// The keys that end a typed entry, after an entry that the editor refused before a cell editor
// opened (`accessRefusal`, `contentRefusal`): Enter, Shift+Enter, Tab, and Shift+Tab. A user types a
// value and one of these keys without a look at the grid between them. When the entry is refused
// and the key still moves, the next value goes into a cell that the user did not choose, and
// replaces what it holds. So these keys leave the active cell and the message as they are. The user
// goes on with a key that only moves (an arrow, Page Up or Page Down, Home, End), a press, or a
// reference. With no typed text, the keys move as before, so they still step through a form with
// locked labels, or past a formula range. The standard states no keys, so this is a rule of the
// editor.

import { cellKey, sheetIndex, xmlPartOf } from '../store/index.ts';
import type { EditRefusal, EditResult } from './cell-input.ts';
import type { EditTarget } from './editing-host.ts';
import { accessRefusal, contentRefusal } from './open-refusal.ts';

/** What the rule reads and calls on the cell editing (`cell-editing.ts`). */
interface HeldEdits {
  /** The refusal of the entry, also while the refusal of a save shows in its place. */
  readonly held: EditRefusal | null;
  readonly target: EditTarget | null;
  /** With `holds`, the refusal keeps Enter and Tab in the cell. */
  refuse(refusal: EditRefusal, by: 'commit', holds: boolean): EditResult;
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
    accessRefusal(target) ??
    (part && contentRefusal(target, part, sheetIndex(part).cells.get(cellKey(row, col))?.el));
  return refused ? edits.refuse(refused, 'commit', true) : null;
}
