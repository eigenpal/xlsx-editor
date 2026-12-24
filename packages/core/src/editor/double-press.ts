// Which cell a `dblclick` on the grid asks to edit. The browser alone decides the timing: it sends
// `dblclick` by the setting of the user, also when the second press became a drag, and also when
// the two presses are a few pixels apart on two cells. So the pointer input (`grid-pointer.ts`)
// records what its last two presses selected, and only two plain presses on one cell edit it. It
// reads no clock.
//
// The grid can move between the presses, with no action of the user. The first press can commit
// an open edit: the page can then take room above the grid, or a row (`x:row/@ht`, `CT_Row`,
// ECMA-376 Part 1, 18.3.1.73) gets taller. The second press, at the same place, then selects
// another cell. That is right for a single press, and at the press nothing tells the two apart.
// The `dblclick` does. So the record keeps the grid as the user saw it at the first press. When
// the second press points at the first cell in it, the first cell is the target. An action that
// moves the cells or the selection on purpose between the presses gives no such target.
//
// A third press at the same place has the same problem: the editor opened on the first cell, which
// moved away, so the press commits it and selects the cell that is there now. A press alone cannot
// tell a third click from a later aim. The `click` of the browser counts (`UIEvent.detail`), so
// `repeated` gives the first cell again. A later click, which the browser counts as a new first
// one, keeps the cell that it selected.
//
// A message can also cover the first cell, such as one in the last row, so the second press is not
// on the grid (`strip-press.ts`). Then `covered` gives the first cell.
//
// The target becomes the active cell (`x:selection/@activeCell`, `CT_Selection`, Part 1,
// 18.3.1.78). The standard does not describe a pointer: `double-press.test.ts` holds the rule.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { hitIn, type ClientPoint, type SeenGrid } from './painted-hit.ts';
import { inRange, sameRange } from './selection.ts';

/** Whether two selections of one range are the same range of the same sheet. */
export const sameTarget = (a: GridSelection, b: GridSelection): boolean =>
  a.sheetIndex === b.sheetIndex && sameRange(a.range, b.range);

/** One primary press. */
interface Press {
  readonly at: ClientPoint;
  /** The grid at the press, before its commit; null after an action that moves the cells. */
  seen: SeenGrid | null;
  /** The selection after a press with no modifier key; null for any other press, and a drag. */
  result: GridSelection | null;
  /** Whether `result` is the pressed cell, or its merged range. */
  cell: boolean;
}

/** The last two primary presses of one grid surface. */
export class DoublePress {
  #first: Press | null = null;
  #second: Press | null = null;
  /** The cell of the double-click of this series of clicks, until the cells move on purpose. */
  #opened: GridSelection | null = null;

  /**
   * A press starts at `e`, on the grid as `seen`, with `selection` still the one before it. It
   * counts only after `keep` or `land`.
   */
  start(e: ClientPoint, seen: SeenGrid | null, selection: GridSelection | undefined): void {
    const first = (this.#first = this.#second);
    // A key or a command selected other cells since the first press.
    if (first?.result && !(selection && sameTarget(first.result, selection))) first.seen = null;
    // The fields of the event only: an event keeps its DOM target.
    const at = { clientX: e.clientX, clientY: e.clientY };
    this.#second = { at, seen, result: null, cell: false };
  }

  /** The press selected `cell` alone, with no modifier key: `selection` is the result. */
  keep(selection: GridSelection | undefined, cell: GridPoint): void {
    if (!this.#second || !selection || !inRange(selection.range, cell)) return;
    this.#second.result = selection;
    this.#second.cell = true;
  }

  /** The press was on a heading, with no modifier key: `selection` is the result. */
  land(selection: GridSelection | undefined): void {
    if (this.#second) this.#second.result = selection ?? null;
  }

  /**
   * The pointer moved during the press, and `selection` is the result. A press that extends the
   * selection is a drag from then on, also when the pointer comes back. A move inside the cell, or
   * inside its merged range, extends nothing. A resize drag gives no selection.
   */
  follow(selection: GridSelection | undefined): void {
    const press = this.#second;
    if (press?.result && !(selection && sameTarget(press.result, selection))) press.result = null;
  }

  /** The result of the last press, or null (`pick-press.ts`). */
  get last(): GridSelection | null {
    return this.#second?.result ?? null;
  }

  /**
   * The last press is the second one of a double-click whose first press pointed at another place
   * of the grid: that cell, and the grid as the user saw it then, or null. The last press then
   * counts as one on that cell, also for a third one at the same place.
   */
  again(): { readonly cell: GridSelection; readonly seen: SeenGrid } | null {
    const [a, b] = [this.#first, this.#second];
    const cell = b?.result ? this.target(b.result) : null;
    if (!a?.seen || !b?.result || !cell || (b.cell && sameTarget(cell, b.result))) return null;
    this.#second = { at: b.at, seen: a.seen, result: cell, cell: true };
    return { cell, seen: a.seen };
  }

  /** The user moves the cells, or a change moves their addresses: no press keeps its grid. */
  forgetSeen(): void {
    for (const press of [this.#first, this.#second]) if (press) press.seen = null;
    this.#opened = null;
  }

  /**
   * The cell that both presses pointed at, or null. `selection` is the selection now: it must
   * still be the result of the second press.
   */
  target(selection: GridSelection | undefined): GridSelection | null {
    const [a, b] = [this.#first, this.#second];
    if (!a?.cell || !a.result || !b?.result || !selection) return null;
    if (!sameTarget(b.result, selection)) return null;
    if (b.cell && sameTarget(a.result, b.result)) return a.result;
    // At another zoom the user sees another grid.
    if (!a.seen || a.seen.box.scale !== b.seen?.box.scale) return null;
    const hit = hitIn(a.seen, b.at);
    return hit.kind === 'cells' && inRange(a.result.range, hit.cell) ? a.result : null;
  }

  /** The double-click edits `target`: the next press starts a new pair. */
  open(target: GridSelection): void {
    this.reset();
    this.#opened = target;
  }

  /** Another series of clicks starts. */
  close(): void {
    this.#opened = null;
  }

  /**
   * The cell of the double-click that a further click of the same series repeats, when its press
   * selected another place of the sheet, or null. `selection` is the selection now.
   */
  repeated(selection: GridSelection | undefined): GridSelection | null {
    const [target, result] = [this.#opened, this.#second?.result];
    if (!target || !result || !selection || !sameTarget(result, selection)) return null;
    const other = target.sheetIndex === selection.sheetIndex && !sameTarget(target, selection);
    return other ? target : null;
  }

  /** Whether the last press on the grid, or the cell of its double-click, is still known. */
  get pending(): boolean {
    return this.#second !== null || this.#opened !== null;
  }

  /**
   * The cell of the last press, when a message covers it now and `e` is at its place in the grid as
   * the user saw it at that press, or null. `selection` is the selection now.
   */
  covered(e: ClientPoint, selection: GridSelection | undefined): GridSelection | null {
    const { cell, seen, result } = this.#second ?? {};
    if (!cell || !seen || !result || !selection || !sameTarget(result, selection)) return null;
    const hit = hitIn(seen, e);
    return hit.kind === 'cells' && inRange(result.range, hit.cell) ? result : null;
  }

  /** Whether `selection` is still the cell that the double-click of this series opened. */
  holdsOpened(selection: GridSelection | undefined): boolean {
    return !!this.#opened && !!selection && sameTarget(this.#opened, selection);
  }

  /** Forget the presses, as when the surface or the workbook goes. */
  reset(): void {
    this.#first = null;
    this.#second = null;
    this.#opened = null;
  }
}
