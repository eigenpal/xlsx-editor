// Whether a `dblclick` on the grid asks to edit a cell. The browser alone decides the timing: it
// sends `dblclick` by the setting of the user, also when the second press became a drag, and also
// when the two presses are a few pixels apart on two cells. So the pointer input
// (`grid-pointer.ts`) records what its last two presses selected, and only two plain presses that
// each selected the same cell and nothing more edit it. It reads no clock.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { inRange, sameRange } from './selection.ts';

const same = (a: GridSelection, b: GridSelection): boolean =>
  a.sheetIndex === b.sheetIndex && sameRange(a.range, b.range);

/** What the last two primary presses of one grid surface selected. */
export class DoublePress {
  /** The cell, or its merged range, that each press selected; null for any other press. */
  #first: GridSelection | null = null;
  #second: GridSelection | null = null;

  /** A press starts. It counts only after `keep`. */
  start(): void {
    this.#first = this.#second;
    this.#second = null;
  }

  /** The press selected `cell` alone, with no modifier key: `selection` is the result. */
  keep(selection: GridSelection | undefined, cell: GridPoint): void {
    this.#second = selection && inRange(selection.range, cell) ? selection : null;
  }

  /**
   * The pointer moved during the press, and `selection` is the result. A press that extends the
   * selection is a drag from then on, also when the pointer comes back. A move inside the cell, or
   * inside its merged range, extends nothing.
   */
  follow(selection: GridSelection | undefined): void {
    if (this.#second && !(selection && same(this.#second, selection))) this.#second = null;
  }

  /** Whether both presses selected the same cell and `selection` is still that cell. */
  edits(selection: GridSelection | undefined): boolean {
    const [a, b] = [this.#first, this.#second];
    return !!a && !!b && !!selection && same(a, b) && same(b, selection);
  }

  /** Forget the presses, as when the surface or the workbook goes. */
  reset(): void {
    this.#first = null;
    this.#second = null;
  }
}
