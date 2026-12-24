// A press on a message that covers the cell of the press before it. The first press of a
// double-click commits an open edit. Directly after the grid, the strip keeps its room, and the
// message of that commit covers no cell. In a layout of a host with the strip elsewhere, the message
// takes the room of the last or the first rows (`strip-hold.ts`). The second press, at the same place,
// is then on the message. The focus would go to the page, and the next keys with it.
//
// The browser counts the clicks at one place (`UIEvent.detail`). So a second or later press of a
// series that started on the grid is meant for the grid: it leaves the focus there. A double-click
// edits the cell that the user saw at the first press, and a third click selects its whole text,
// as they do when the grid is under the pointer (`double-press.ts`). A press selects nothing
// itself, so no other cell can take the next keys. An open formula can take the presses on the grid
// (`pick-press.ts`): the same series then leaves the focus in the field of the formula.
//
// The browser sends the mouse events of a tap after its release. The tap has already selected its
// cell then, and the message can be there: these events are on the message, but the tap is not. So
// `pointerdown` says where a press started.
//
// A first press on a message is meant for the message: it can select the text to copy. With a
// modifier key it selects no text: where the message covers the cell of the last press of a formula,
// it repeats that press. A press on an action, in a message or anywhere else in the chrome, is only
// that action.
//
// The cell stays the active cell (`x:selection/@activeCell`, `CT_Selection`, ECMA-376 Part 1,
// 18.3.1.78). The standard does not describe a pointer: `strip-press.test.ts` holds the rule.

import type { GridPointer } from './grid-pointer.ts';
import type { listener } from './grid-surface.ts';
import { isElementNode } from './host-realm.ts';

/** What acts on its own press inside a message. */
const ACTION = 'a, button, input, select, textarea, summary, [tabindex], [role="button"]';

/** What the presses on a message read and call. */
interface StripPressInput {
  readonly pointer: Pick<GridPointer, 'messagePress' | 'aside' | 'takeCovered' | 'repeatsOpened'>;
  /** The cell editor's input, when one is open. */
  input(): HTMLTextAreaElement | null;
  beginEdit(text: undefined, mode: 'edit'): void;
}

/** Whether an event is on the text or the background of a message, not on an action in it. */
function onMessage({ target }: MouseEvent): boolean {
  if (!isElementNode(target)) return false;
  const strip = target.closest('.xlsx-status-strip');
  // The page around the editor can be focusable itself: only an action in the strip counts.
  return !!strip && !strip.contains(target.closest(ACTION));
}

/** Listen to the presses on the messages of the editor around `scroller`. */
export function bindStripPress(
  on: ReturnType<typeof listener>,
  scroller: HTMLElement,
  s: StripPressInput
): void {
  // The adapter mounts the strip after the grid, so the root of the editor listens.
  const root = scroller.closest<HTMLElement>('.xlsx-editor');
  if (!root) return;
  on(root, 'pointerdown', (e) => void (s.pointer.messagePress = onMessage(e)));
  on(root, 'mousedown', (e) => {
    if (e.button !== 0 || !onMessage(e)) return;
    if (s.pointer.aside(e)) e.preventDefault();
  });
  on(root, 'dblclick', (e) => {
    if (onMessage(e) && s.pointer.takeCovered(e)) s.beginEdit(undefined, 'edit');
  });
  on(root, 'click', (e) => {
    if (e.detail < 3 || !onMessage(e) || !s.pointer.repeatsOpened()) return;
    if (!s.input()) s.beginEdit(undefined, 'edit');
    s.input()?.select();
  });
}
