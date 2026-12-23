// The checks of the editing commands (`cell-editing.ts`), split from it so that each file stays
// within its line limit: which refusals are announced once, which refusals name the command
// that they stopped, and whether a point is a cell of the grid.

import type { GridPoint } from '../contracts/index.ts';
import { MAX_COLS, MAX_ROWS } from '../store/index.ts';
import type { EditRefusal } from './cell-input.ts';

/**
 * The refusals that every press of a key repeats alike: view mode, a locked cell, a cell that
 * no commit can change (`cell-alternate-content`, `shared-formula`), a hidden cell, and an undo or a redo with
 * nothing to step, and any command during a load. Each is announced once, until another
 * message replaces it.
 */
export const ONCE = new Set<EditRefusal['code']>([
  'view-mode',
  'locked',
  'cell-alternate-content',
  'shared-formula',
  'cut-wrapped-value',
  'hidden-entry',
  'nothing-to-undo',
  'nothing-to-redo',
  'loading',
]);

/**
 * The commands of `cell-editing.ts` whose `cell-alternate-content` or `shared-formula` refusal
 * names them (`refusalText`). `commit` is the commit of an open cell edit, which leaves the cell
 * editor open. The cut sets its own command (`clipboard.ts`).
 */
const NAMED_COMMANDS = new Set<EditRefusal['command']>([
  'clear',
  'clearAll',
  'paste',
  'merge',
  'commit',
]);
/** The codes whose refusal of a clear, a paste, a merge, or a commit names that command. */
const NAMES_COMMAND = new Set<EditRefusal['code']>(['cell-alternate-content', 'shared-formula']);

/** The commands of the table dialog (`table-dialog.ts`). Each refusal of one names it. */
const TABLE_COMMANDS = new Set<EditRefusal['command']>(['sort', 'filter']);

/**
 * The refusal with the command that it stopped, where its message names that command: a `locked`
 * refusal, any refusal of a table command, and a `cell-alternate-content` or `shared-formula`
 * refusal of a clear, a paste, a merge, or a commit. A `locked` commit is a value edit: its rule
 * names the message.
 */
export function namedRefusal(refusal: EditRefusal, command: EditRefusal['command']): EditRefusal {
  const named =
    command &&
    (TABLE_COMMANDS.has(command) ||
      (refusal.code === 'locked' && command !== 'commit') ||
      (NAMES_COMMAND.has(refusal.code) && NAMED_COMMANDS.has(command)));
  return named ? { ...refusal, command } : refusal;
}

/** What a refusal stopped: the open of a cell editor (`begin`, a key) or a command. */
export type RefusedBy = 'open' | NonNullable<EditRefusal['command']>;

/** Appended to an announcement that equals the current one, so it is announced again. */
export const REANNOUNCE = ' ';

/** Whether a point is a cell of the grid: 0-based integer coordinates inside the bounds. */
export const inGrid = (p: GridPoint): boolean =>
  Number.isInteger(p.row) &&
  Number.isInteger(p.col) &&
  p.row >= 0 &&
  p.row < MAX_ROWS &&
  p.col >= 0 &&
  p.col < MAX_COLS;
