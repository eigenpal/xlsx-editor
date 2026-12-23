// The edits of a connected session that did not get a confirmed value: the server refused them, or
// it can have applied them. The status strip names them until each cell is resolved, or until the
// host removes the edit (`EditorConnection.cancel`). A pending edit, a receipt for other cells and
// a calculation end nothing. This module sends nothing and changes no cell: the user or the host
// decides what to enter again.
//
// - A cell is resolved when the server confirms a later write or clear of it, in one edit or in
//   several, and when the user enters its confirmed value again, which sends nothing.
// - A cell is also resolved when it holds the entered value in the confirmed copy
//   (`confirmed-cells.ts`): nothing of the input is missing. So a refused paste over cells that
//   were confirmed before counts only the cells that differ. An undo or a redo can bring the
//   value back too. The session settles these cells only while its copy is the revision of the
//   server (`settle`). Before that, each cell of an unknown edit counts.
// - A clear counts the cells that held content when it left. An empty cell misses nothing.
// - A clear of cells that hidden lines split can send no op for an empty cell (`clearManyOps`). The
//   session then adds the shown cells with a notice (`cells`) to the clear that it confirms.
// - An undo or a redo names no cell. It leaves when the server confirms a later undo or redo.
// - A cell in two refused edits counts once.
//
// The cells come from `x:c/@r` (`ST_CellRef`, ECMA-376 Part 1, 18.18.7) and from the ranges of a
// clear (`ST_Ref`, 18.18.62). Of a range, only the cells that exist are read.
//
// Work: nothing without such an edit. A kept edit costs its cells once, and a clear the cells of
// its rows. A receipt costs its own cells for each kept edit, which `MAX_UNCONFIRMED_INPUTS`
// caps. A new kept edit and a confirmed step compare each kept cell once.

import {
  cellKey,
  formatCellRef,
  keyAddress,
  parseCellRef,
  rangeBounds,
  type CellInput,
  type RangeBox,
} from '../store/index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';
import type { ConfirmedCells } from './confirmed-cells.ts';
import { mightHaveApplied } from './connection/inputs.ts';
import type { ConnectionCommand, ConnectionOp } from './connection/types.ts';
import { REANNOUNCE } from './editing-checks.ts';

/** The edits of one outcome, as the status strip reports them. @internal */
export interface EditOutcome {
  /** The cells without a confirmed value, each counted once. */
  readonly cells: number;
  /** The first cell of the oldest such edit, or null when only undo and redo steps remain. */
  readonly first: { readonly sheet: string; readonly ref: string } | null;
  /** The undo and redo steps. */
  readonly steps: number;
  /**
   * What can work next: enter the values `again`, enter `fewer` cells at a time, or start a new
   * session because this one is `full`.
   */
  readonly advice: 'again' | 'fewer' | 'full';
  /** The text equals the text before it, for a newer edit: it is announced again. */
  readonly repeated: boolean;
}

/** The outcomes that the status strip reports, each null when no edit has it. @internal */
export interface EditOutcomes {
  /** The server did not apply these edits. */
  readonly refused: EditOutcome | null;
  /** The server can have applied these edits. */
  readonly unknown: EditOutcome | null;
}

type Kind = keyof EditOutcomes;

/** The part of a command that names its cells. */
type Targets =
  | { readonly kind: 'edit'; readonly ops: readonly Pick<ConnectionOp, 'op' | 'sheet' | 'ref'>[] }
  | { readonly kind: 'undo' | 'redo' };

/** An edit without a confirmed value, with the cells that still wait for one. */
interface Kept {
  readonly inputId: number;
  readonly kind: Kind;
  readonly step: boolean;
  readonly advice: EditOutcome['advice'];
  /** The entered value of each cell, by sheet and `cellKey`. No map of a sheet is empty. */
  readonly cells: Map<string, Map<number, CellInput>>;
}

const EMPTY: CellInput = Object.freeze({ type: 'empty' });

const inside = ([top, left, bottom, right]: RangeBox, key: number): boolean => {
  const { row, col } = keyAddress(key);
  return row >= top && row <= bottom && col >= left && col <= right;
};

/** The outcome kind of an input that left with `reason`. */
function kindOf(reason: string): Kind {
  // The server applied this one, and the editor could not show it.
  return reason === 'not-mirrored' || mightHaveApplied(reason) ? 'unknown' : 'refused';
}

function adviceFor(command: ConnectionCommand, reason: string): EditOutcome['advice'] {
  if (reason !== 'write-capacity') return 'again';
  return command.kind === 'edit' && command.ops.length > 1 ? 'fewer' : 'full';
}

/** The entered values of `command`. The last op of a cell counts. */
function inputsOf(command: ConnectionCommand, confirmed: ConfirmedCells): Kept['cells'] {
  const cells: Kept['cells'] = new Map();
  const put = (sheet: string, key: number, input: CellInput) => {
    const on = cells.get(sheet) ?? new Map<number, CellInput>();
    cells.set(sheet, on.set(key, input));
  };
  for (const op of command.kind === 'edit' ? command.ops : []) {
    if (op.op === 'clearValues') {
      const box = rangeBounds(op.ref);
      if (box) for (const key of confirmed.filled(op.sheet, box)) put(op.sheet, key, EMPTY);
      continue;
    }
    const at = parseCellRef(op.ref);
    if (at) put(op.sheet, cellKey(at.row, at.col), op.value);
  }
  return cells;
}

/** The first cell of `kept` by row and then by column, or null for a step. */
function topCell({ cells }: Kept): EditOutcome['first'] {
  for (const [sheet, on] of cells) {
    let top = Infinity;
    for (const key of on.keys()) top = Math.min(top, key);
    return { sheet, ref: formatCellRef(keyAddress(top)) };
  }
  return null;
}

/** The cells of all `kept` edits, each once. */
function countCells(kept: readonly Kept[]): number {
  const all = new Map<string, Set<number>>();
  for (const k of kept)
    for (const [sheet, on] of k.cells) {
      const keys = all.get(sheet) ?? new Set<number>();
      for (const key of on.keys()) keys.add(key);
      all.set(sheet, keys);
    }
  let count = 0;
  for (const keys of all.values()) count += keys.size;
  return count;
}

/** Take the cell at `key` out of `kept`. */
function drop({ cells }: Kept, sheet: string, key: number): void {
  const on = cells.get(sheet);
  if (on?.delete(key) && on.size === 0) cells.delete(sheet);
}

const NONE: EditOutcomes = Object.freeze({ refused: null, unknown: null });

const isResolved = ({ step, cells }: Kept): boolean => !step && cells.size === 0;

/** What one session keeps of its edits without a confirmed value. */
export class OutcomeBook {
  #kept: Kept[] = [];
  #facts: EditOutcomes = NONE;
  #dirty = false;
  #unsettled = false;
  /** The input ids that were kept since the facts were read. */
  readonly #fresh = new Set<number>();

  /** Keep `command`, which left the pending edits with `reason`, over the `confirmed` cells. */
  keep(
    inputId: number,
    command: ConnectionCommand,
    reason: string,
    confirmed: ConfirmedCells
  ): void {
    const kind = kindOf(reason);
    const step = command.kind !== 'edit';
    const cells = inputsOf(command, confirmed);
    if (!step && cells.size === 0) return;
    this.#kept.push({ inputId, kind, step, advice: adviceFor(command, reason), cells });
    this.#fresh.add(inputId);
    this.#dirty = true;
    this.#unsettled = true;
  }

  /** The server confirmed `command`: its cells have a value that is newer than the kept input. */
  confirm(inputId: number, command: Targets): void {
    // A step that a cancelled edit held back can be newer than the edit that this receipt is for.
    const earlier = this.#kept.filter((k) => k.inputId < inputId);
    if (earlier.length === 0) return;
    if (command.kind !== 'edit') {
      this.#unsettled = true;
      return this.#leave((k) => k.step && k.inputId < inputId);
    }
    for (const { op, sheet, ref } of command.ops) {
      const box = rangeBounds(ref);
      if (!box) continue;
      for (const k of earlier) {
        if (op === 'setCellValue') drop(k, sheet, cellKey(box[0], box[1]));
        else
          for (const key of k.cells.get(sheet)?.keys() ?? [])
            if (inside(box, key)) drop(k, sheet, key);
      }
    }
    this.#leave(isResolved);
  }

  /** The cells of `sheet` that wait for a confirmed value, each once. */
  cells(sheet: string): GridPoint[] {
    const keys = new Set(this.#kept.flatMap((k) => [...(k.cells.get(sheet)?.keys() ?? [])]));
    return Array.from(keys, keyAddress);
  }

  /** Whether a kept cell can hold its value now: a kept edit or a confirmed step is new. */
  get unsettled(): boolean {
    return this.#unsettled;
  }

  /**
   * Take out each cell that holds its entered value. `confirmed` must be the state of the server.
   * The value is the last one that the user entered for the cell up to that edit, so an earlier
   * edit of the same cell misses nothing either.
   */
  settle(confirmed: ConfirmedCells): void {
    this.#unsettled = false;
    this.#kept.forEach((kept, at) => {
      for (const [sheet, on] of kept.cells)
        for (const [key, input] of on)
          if (confirmed.holds(sheet, key, input))
            for (const k of this.#kept.slice(0, at + 1)) drop(k, sheet, key);
    });
    this.#leave(isResolved);
  }

  /** The host reviewed the edit, or the session dropped it. */
  remove(inputId: number): void {
    this.#leave((k) => k.inputId === inputId);
  }

  /** The facts now. The same objects until they change, so a view can compare them. */
  outcomes(): EditOutcomes {
    if (this.#dirty) {
      this.#dirty = false;
      const refused = this.#read('refused');
      const unknown = this.#read('unknown');
      this.#facts = refused || unknown ? { refused, unknown } : NONE;
      this.#fresh.clear();
    }
    return this.#facts;
  }

  #leave(gone: (kept: Kept) => boolean): void {
    this.#kept = this.#kept.filter((k) => !gone(k));
    this.#dirty = true;
  }

  #read(kind: Kind): EditOutcome | null {
    const kept = this.#kept.filter((k) => k.kind === kind);
    if (kept.length === 0) return null;
    const cells = countCells(kept);
    const steps = kept.filter((k) => k.step).length;
    const oldest = kept.find((k) => !k.step);
    const first = oldest ? topCell(oldest) : null;
    const has = (a: EditOutcome['advice']) => kept.some((k) => k.advice === a);
    const advice = has('full') ? 'full' : has('fewer') && cells > 1 ? 'fewer' : 'again';
    const last = this.#facts[kind];
    const equal =
      last?.cells === cells &&
      last.first?.sheet === first?.sheet &&
      last.first?.ref === first?.ref &&
      last.steps === steps &&
      last.advice === advice;
    if (equal && !kept.some((k) => this.#fresh.has(k.inputId))) return last;
    return { cells, first, steps, advice, repeated: equal && !last.repeated };
  }
}

/**
 * The full and the brief text of an outcome. Without `next`, the full text gives no advice:
 * another notice says that the session takes no edit now.
 */
export function outcomeText(
  kind: Kind,
  { cells, first, steps, advice, repeated }: EditOutcome,
  next: boolean,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  const say = (key: string, params?: Readonly<Record<string, string | number>>) =>
    t(`status.connection.${kind}.${key}`, params);
  const text: string[] = [];
  let brief = say('stepsShort');
  if (first) {
    const at = { cell: first.ref, sheet: displayName(first.sheet) };
    const one = cells === 1;
    text.push(say(one ? 'text' : 'many', { ...at, count: cells }));
    brief = say(one ? 'short' : 'manyShort', { ...at, count: cells - 1 });
  }
  if (steps > 0) text.push(say('steps', { count: steps }));
  if (next && kind === 'unknown') text.push(say('check'));
  else if (next && first) text.push(say(advice));
  else if (next) text.push(say(advice === 'full' ? 'stepsFull' : 'stepsAgain'));
  return { text: text.join(' ') + (repeated ? REANNOUNCE : ''), brief };
}
