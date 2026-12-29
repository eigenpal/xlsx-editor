// The cells that the waiting commands of a connected editor can change. The mirror store holds a
// cell as its last receipt left it (`connected-editor.ts`), so text that equals the content of a
// cell tells nothing about a cell that a waiting command changes: the user can be restoring that
// content. Such text goes to the writer. Every other cell keeps what it holds, and an equal text
// must not write it: a value op stores plain content, so it would drop the runs of a rich text
// (`CT_Rst`, ECMA-376 Part 1, 18.4.8), turn an error into text (`x:c/@t="e"`, `ST_CellType`,
// 18.18.11), drop the stored result of a formula (`x:v`, 18.3.1.96), or meet an array formula
// (`x:f/@t="array"`, `CT_CellFormula`, 18.3.1.40), which refuses the whole edit.
//
// An edit names its cells. An undo or a redo names none, so this file keeps the cells of each
// history step. A session starts on a workbook with no history, so each step comes from a command
// that the session applied. The waiting commands then move over a copy of those steps, as the
// store moves them (`connected-history.ts`). Each step that a waiting command moves counts, also
// when a later one moves it back: an edit can land without the undo that waits behind it. When a
// command ends without effect, the client keeps each later undo and redo and still sends each
// later edit (`connection/inputs.ts`). So an undo or a redo that runs moves the step that it moves
// here, and these steps cover every outcome.
//
// A cell in an array or data table range (`x:f/@t`, `ST_CellFormulaType`, 18.18.6, with its `x:f/@ref`)
// never takes an equal text. The store refuses each value and each clear that meets such a range, in
// the editor and at the writer, so no waiting command can change the cell, and an equal text there
// would refuse the whole paste. A locked cell is left out for the same reason, by the session
// (`ConnectedSession.changes`).
//
// Limit: a cell that the user changed and restored, both still waiting, takes an equal text as
// plain content, although the restore can land. A lost entry would be worse than lost runs.
//
// Work: one pass over the ops of the waiting commands and of the steps that they move, only when
// a command waits. A step keeps one number for each cell and four for each range, no value. The
// array ranges are read in one pass, at the first equal text over a changed cell. A file sets their
// number, so `MAX_ARRAY_TESTS` bounds the tests: past it, the text goes to the writer.

import { parseCellRef, type XmlPart } from '../store/index.ts';
import { arrayFormulaWhere } from '../store/store/cells.ts';
import type { ConnectionCommand, ConnectionOp } from './connection/types.ts';

/** The columns of the grid (ECMA-376 Part 1, 18.3.1.73): a cell is one number, row by row. */
const COLS = 16_384;

/** The cells of one sheet that one command writes. */
interface SheetCells {
  readonly sheet: string;
  readonly cells: Float64Array;
  /** The first row and column and the last row and column of each cleared range. */
  readonly ranges: Float64Array;
}

/** The cells that one command writes. The object is the identity of its history step. */
type Step = readonly SheetCells[];

/** The first and the last cell of a reference; the whole sheet for one that does not read. */
function boxOf(ref: string): [number, number, number, number] {
  const [from, to = from, more] = ref.split(':');
  const a = parseCellRef(from!);
  const b = parseCellRef(to!);
  if (!a || !b || more !== undefined) return [0, 0, Infinity, Infinity];
  return [
    Math.min(a.row, b.row),
    Math.min(a.col, b.col),
    Math.max(a.row, b.row),
    Math.max(a.col, b.col),
  ];
}

function stepOf(ops: readonly ConnectionOp[]): Step {
  const sheets = new Map<string, { cells: number[]; ranges: number[] }>();
  for (const { sheet, ref } of ops) {
    let into = sheets.get(sheet);
    if (!into) sheets.set(sheet, (into = { cells: [], ranges: [] }));
    const [top, left, bottom, right] = boxOf(ref);
    if (top === bottom && left === right) into.cells.push(top * COLS + left);
    else into.ranges.push(top, left, bottom, right);
  }
  return [...sheets].map(([sheet, { cells, ranges }]) => ({
    sheet,
    cells: Float64Array.from(cells),
    ranges: Float64Array.from(ranges),
  }));
}

/** Whether a waiting command can change a cell. */
export type CellChanges = (row: number, col: number) => boolean;

/** The most tests of one cell against one array range that a paste makes. */
export const MAX_ARRAY_TESTS = 1 << 24;

/** Whether an array or data table range of `part` holds a cell. False past `MAX_ARRAY_TESTS`. */
function inArrayOf(part: XmlPart): CellChanges {
  let boxes: (readonly [number, number, number, number])[] | undefined;
  let tests = MAX_ARRAY_TESTS;
  return (row, col) => {
    if (!boxes) {
      const all: (readonly [number, number, number, number])[] = (boxes = []);
      arrayFormulaWhere(part, (box) => {
        all.push(box);
        return false;
      });
    }
    tests -= boxes.length;
    if (tests < 0) return false;
    return boxes.some(([r0, c0, r1, c1]) => row >= r0 && row <= r1 && col >= c0 && col <= c1);
  };
}

/** The steps of a history, the next one to move last. */
interface Steps {
  readonly undo: Step[];
  readonly redo: Step[];
}

export class ConnectedCells {
  readonly #steps: Steps = { undo: [], redo: [] };
  /** The step of each command, so a command that waits and then applies is read once. */
  readonly #read = new WeakMap<ConnectionCommand, Step>();

  /** Follow a command that the store applied. `depth` is its history now, with dropped steps. */
  applied(
    command: ConnectionCommand,
    depth: { readonly undo: number; readonly redo: number }
  ): void {
    const { undo, redo } = this.#steps;
    this.#move(this.#steps, command);
    // The store drops the steps that are the farthest from the workbook.
    undo.splice(0, undo.length - depth.undo);
    redo.splice(0, redo.length - depth.redo);
  }

  /**
   * The cells of `sheet` that `waiting` can change, or null when it changes none there. `part` is
   * the worksheet, whose array and data table ranges no command changes.
   */
  changes(
    waiting: readonly ConnectionCommand[],
    sheet: string,
    part?: XmlPart
  ): CellChanges | null {
    if (waiting.length === 0) return null;
    const steps: Steps = { undo: [...this.#steps.undo], redo: [...this.#steps.redo] };
    const moved = new Set<Step>();
    for (const command of waiting) {
      const step = this.#move(steps, command);
      if (step) moved.add(step);
    }
    const cells = new Set<number>();
    const ranges: number[] = [];
    for (const step of moved)
      for (const on of step) {
        if (on.sheet !== sheet) continue;
        for (const cell of on.cells) cells.add(cell);
        for (const edge of on.ranges) ranges.push(edge);
      }
    if (cells.size === 0 && ranges.length === 0) return null;
    const changed: CellChanges = (row, col) => {
      if (cells.has(row * COLS + col)) return true;
      for (let i = 0; i < ranges.length; i += 4)
        if (row >= ranges[i]! && col >= ranges[i + 1]! && row <= ranges[i + 2]!)
          if (col <= ranges[i + 3]!) return true;
      return false;
    };
    if (!part) return changed;
    const inArray = inArrayOf(part);
    return (row, col) => changed(row, col) && !inArray(row, col);
  }

  /** Move over the history as the store does. Returns the step that moved, if there was one. */
  #move({ undo, redo }: Steps, command: ConnectionCommand): Step | undefined {
    if (command.kind === 'edit') {
      let step = this.#read.get(command);
      if (!step) this.#read.set(command, (step = stepOf(command.ops)));
      undo.push(step);
      redo.length = 0;
      return step;
    }
    const [from, to] = command.kind === 'undo' ? [undo, redo] : [redo, undo];
    const step = from.pop();
    if (step) to.push(step);
    return step;
  }
}
