// The record that a Tab run enters: its row, and the column where the run started. Tab moves the
// active cell along the row; Enter after one or more Tab moves goes to the row under the record, in
// the column where the run started, so a user who types a record across the row with Tab starts the
// next record under its first cell.
//
// The run keeps its own row, because the active cell can be in another one: a merged range makes its
// top-left cell active, which holds its content (`x:mergeCells`, `CT_MergeCells`, ECMA-376 Part 1,
// 18.3.1.55). Tab and Enter from the row of that cell would go into another record, or back into the
// same one, and the next value would replace what is there.
//
// When no row shows under the record, Enter keeps the active cell and the run. A run can resume
// when the user returns to the same selection on the original sheet. An arrow key, a pointer press,
// Go To or a move inside a multi-cell selection can replace that selection and end the run.
// The editor keeps the run in memory.
//
// A run is valid only for the selection that its last move made. The identity check detects a new
// selection object from `select` or `setSelection`.

import type { GridPoint, GridSelection } from '../contracts/index.ts';

/** The record of a Tab run. @internal */
export class TabReturn {
  /** `at` is the first cell of the run, in the row of the record. */
  #run: { readonly selection: GridSelection; readonly at: GridPoint } | null = null;

  /** The first cell of the run that made `current`, or null when no Tab run made it. */
  #at(current: GridSelection): GridPoint | null {
    return this.#run?.selection === current ? this.#run.at : null;
  }

  /**
   * The cell that a move of `move` from `cell` starts at. In a run (`inRange`: Enter or Tab), Tab
   * and Shift+Tab start in the row of the record, and Enter at the first cell of the run. Every
   * other move starts at `cell`.
   */
  origin(
    current: GridSelection,
    cell: GridPoint,
    move: readonly [number, number],
    inRange: boolean
  ): GridPoint {
    const at = inRange ? this.#at(current) : null;
    if (!at || move[0] < 0) return cell;
    return move[0] === 0 ? { row: at.row, col: cell.col } : at;
  }

  /**
   * Note a move of `move` from `cell` to `to`, before a merged range takes it, or to null when no
   * cell shows there. `before` is the selection that the move left and `after` the one that it
   * made. A Tab move starts a run or goes on with it. Tab and Enter that go nowhere keep it.
   */
  moved(
    before: GridSelection,
    cell: GridPoint,
    to: GridPoint | null,
    after: GridSelection,
    move: readonly [number, number],
    inRange: boolean
  ): void {
    if (after === before) return;
    const at = this.#at(before);
    this.end();
    if (!inRange || move[0] < 0) return;
    if (!to) this.#run = at && { selection: after, at };
    else if (move[0] === 0)
      this.#run = { selection: after, at: { row: to.row, col: (at ?? cell).col } };
  }

  /** End the run. */
  end(): void {
    this.#run = null;
  }
}
