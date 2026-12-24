// The presses on the grid that an open formula takes (`formula-draft.ts`), while the grid moves.
// These presses never reach the selection of the grid pointer, but the grid can move under them in
// the same way: a pick clears the message of a refused commit, and a refused press brings one. So
// they follow the same three rules as a press that selects.
//
// - The status strip keeps its height from a press that writes to the end of its drag
//   (`strip-hold.ts`).
// - When the grid moves for another reason, the drag stays on the row and the column that it last
//   read, while the pointer stays where they were (`grid-motion.ts`).
// - The second press of a double-click is meant for the cell of the first one, as the user saw it
//   then (`double-press.ts`). At the press nothing tells a double-click from a later aim. The
//   browser counts the clicks (`UIEvent.detail`), and gives the count with the `mousedown` that
//   follows, so the draft first takes the cell under the pointer, and then the cell of `again`.
//   A changed text, a moved caret, and a movement of the cells on purpose give no such cell.
//
// No rule reads where the message is, or a clock. A reference designates cells of the worksheet
// (ECMA-376 Part 1, 18.17.2.3). The standard does not describe a pointer: the test
// `__tests__/formula-press-moves.test.ts` holds these rules.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { DoublePress } from './double-press.ts';
import { sameDraft, type Draft, type LiveReference } from './formula-draft-history.ts';
import { HeldLines } from './grid-motion.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { seenGrid, type ClientPoint, type SeenGrid } from './painted-hit.ts';
import type { StripHold } from './strip-hold.ts';

/** What the presses read and hold of the grid pointer. */
interface PickPressHost {
  /** The painted grid that the user sees, or null. */
  seen(): PaintedGrid | null;
  /** What the paint shows besides its geometry (`GridPointerHost.scene`). */
  scene(): readonly unknown[];
  readonly strip: StripHold;
  /** How far past the place of its row a drag stays on the row, in CSS pixels. */
  readonly slop: number;
}

/** The first press of a double-click: its cell, and the grid as the user saw it then. */
export interface FirstPick {
  readonly cell: GridPoint;
  readonly seen: SeenGrid;
}

/** The last presses that the open formula of one grid surface took. */
export class PickPress {
  readonly #host: PickPressHost;
  readonly #double = new DoublePress();
  /** The draft before the last press, and as that press left it. */
  #before: Draft | null = null;
  #left: Draft | null = null;
  #lines: HeldLines | null = null;

  constructor(host: PickPressHost) {
    this.#host = host;
  }

  /**
   * The draft `before` takes a press at `e`, also one that it refuses. `cell` is the pressed cell,
   * or its merged range. `heading`: the press is on a heading, so it points at no cell.
   */
  start(e: ClientPoint, cell: GridSelection, heading: boolean, before: Draft): void {
    const [grid, last] = [this.#host.seen(), this.#double.last];
    const same = !!last && !!this.#left && sameDraft(this.#left, before);
    const holds = same && last.sheetIndex === cell.sheetIndex;
    this.#double.start(e, grid && seenGrid(grid), holds ? last : undefined);
    if (heading) this.#double.land(cell);
    else this.#double.keep(cell, cell.active);
    this.#before = this.#left = before;
  }

  /** The last press wrote its reference: the caret is after it. */
  wrote({ text, caret }: LiveReference): void {
    this.#left = { text, start: caret, end: caret };
  }

  /** Whether the last press wrote text that `text` still has. */
  changed(text: string): boolean {
    return !!this.#before && this.#before.text !== text && this.#left?.text === text;
  }

  /**
   * The last press repeats the one before it, by the count of the browser: the cell of that one,
   * when the last press pointed at another place of a grid that moved since, or null.
   */
  again(): FirstPick | null {
    const first = this.#double.again();
    return first && { cell: first.cell.active, seen: first.seen };
  }

  /**
   * A mouse press at `e` writes: until `release`, no message moves the grid, and `read` holds the
   * row and the column. `seen`: the grid that the user aimed at, when it is not the one now.
   */
  hold(e: ClientPoint, seen?: SeenGrid): void {
    const grid = this.#host.seen();
    if (!grid) return;
    const { stage } = grid;
    // A repeated press holds the height that the strip had at its `pointerdown`.
    if (!this.#host.strip.active) this.#host.strip.start(stage);
    const [now, scene] = [seen ?? seenGrid(grid), this.#host.scene()];
    this.#lines = new HeldLines(e, stage, now, scene, this.#host.slop);
  }

  /** The cell that a drag to `at` reads on `grid`, or null with no drag. */
  read(at: ClientPoint, grid: PaintedGrid): GridPoint | null {
    return this.#lines?.read(at, grid.stage, seenGrid(grid), this.#host.scene()) ?? null;
  }

  /** The user scrolled the grid in the drag: the lines under the pointer are others. */
  scrolled(): void {
    this.#lines?.forget();
  }

  /** The drag points at another cell: it is no press of a double-click from then on. */
  follow(): void {
    this.#double.follow(undefined);
  }

  /** The drag ended, in any way: the strip takes the room of its messages. */
  release(): void {
    this.#lines = null;
    this.#host.strip.end();
  }

  /** The user moves the cells, or a change moves their addresses. */
  forgetSeen(): void {
    this.#double.forgetSeen();
  }

  /** Whether the formula took the last press on the grid. */
  get pending(): boolean {
    return this.#double.pending;
  }

  /**
   * Whether a press on a message repeats the last press, which the message now covers. With a
   * modifier key it selects no text of the message, also when the browser counts it as a first one.
   */
  covered(e: MouseEvent): boolean {
    if (!(e.shiftKey || e.altKey || e.ctrlKey || e.metaKey)) return false;
    return this.#double.covered(e, this.#double.last ?? undefined) !== null;
  }

  /** Forget the presses: the grid takes a press, or the formula, the surface, or the workbook goes. */
  reset(): void {
    this.#double.reset();
    this.#before = this.#left = null;
  }
}
