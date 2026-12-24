// The key table of the grid (the scroll container that holds the focus), in one place:
//
// | Key                                   | Action                                         |
// | ------------------------------------- | ---------------------------------------------- |
// | Mod+Z; Mod+Shift+Z and Mod+Y          | Undo; redo (`historyShortcutOf`)               |
// | Mod+B, Mod+I, Mod+U                   | Toggle bold, italic, underline on the selection |
// | A character, or an input method key   | Start an edit with that text                   |
// | F2                                    | Edit the active cell in place                  |
// | Backspace                             | Start an edit with empty text                  |
// | Delete                                | Clear the values of the selection, keep format |
// | Arrows, Shift+arrows, Mod+arrows      | Move, extend, jump to the data edge            |
// |                                       | (a row or column band extends as a band)       |
// | Page Up, Page Down                    | Move by a page                                 |
// | Home                                  | Go to the row start, and scroll the columns    |
// |                                       | after a frozen band back to their start        |
// | End                                   | Go to the last cell of the row that holds      |
// |                                       | content (`rowEnd`), or stay in an empty row    |
// | Mod+Home                              | Go to the first cell, and scroll the pane      |
// |                                       | after a frozen band back to its start          |
// | Mod+End                               | Go to the last row and column with content     |
// |                                       | (in these moves, a hidden row or column takes  |
// |                                       | no selection, and Shift extends)               |
// | Enter, Tab (with Shift)               | Move down or right (up or left); Enter after   |
// |                                       | Tab goes to the row under the record, in the   |
// |                                       | column where the Tab run started, or stays     |
// |                                       | when no row shows there (`tab-return.ts`)      |
// |                                       | (inside a multi-cell selection: move the active |
// |                                       | cell in it, wrap, and keep the range; in a     |
// |                                       | selection of several ranges, go on to the next |
// |                                       | range, in the order of selection)              |
// |                                       | (after typed text that the cell refused: stay, |
// |                                       | with the message, see `held-entry.ts`)         |
// | Shift+Tab in column A; Tab in the last | Leave the grid for the previous or next control |
// | Alt+Page Up, Alt+Page Down            | The previous or next sheet                     |
// | Mod+Shift+=, Mod+- on whole rows      | Insert, delete the selected rows (or columns)  |
// | Mod+A; Mod+plus, Mod+minus, Mod+0     | Select all; zoom in, out, to 100%             |
// | Shift+Space; Mod+Space                | Select the whole rows; the whole columns       |
// | Mod+C, Mod+X, Mod+V                   | Not handled here: the browser fires `copy`,    |
// |                                       | `cut`, and `paste` (`clipboard-events.ts`)     |
// | Escape                                | End a pending copy or cut; with none, arm      |
// |                                       | the exit: the next Tab or Shift+Tab leaves it  |
// |                                       | (`grid-exit.ts`, read before and after this    |
// |                                       | table in `surface-render.ts`)                  |
//
// F6 and Shift+F6 move the keyboard among the editor's regions; the adapter's viewport handles
// them, so they pass through this table.
//
// Only a key whose target is the grid itself acts: a key typed in the cell editor, or in any
// element of the host page, never reaches this table.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { historyShortcutOf } from './history-shortcut.ts';
import {
  extendTo,
  inRange as holds,
  landing,
  samePoint,
  selectBand,
  step,
  withActiveRange,
  type Merges,
} from './selection.ts';
import type { CellEditMode } from './cell-editor.ts';
import { selectionBand, type FormatToggle } from '../automation/index.ts';
import { MAX_ROWS, type StructuralOpName } from '../store/index.ts';
import type { TabReturn } from './tab-return.ts';
import { cycleSelection } from './range-cycle.ts';
import { nearestShown, rowEnd, type HiddenLines, type SheetFacts } from './sheet-facts.ts';

/** What the key table reads and calls on the editor. */
export interface GridKeyHost {
  readonly selection: GridSelection;
  /** The moving corner of an extended selection. */
  readonly focusCell: GridPoint;
  readonly merges: Merges;
  hidden(): HiddenLines;
  readonly pageRows: number;
  /** The cells that hold content: the last row and column of them, and those of one row. */
  facts(): Pick<SheetFacts, 'lastRow' | 'lastCol' | 'row'>;
  dataEdge(from: GridPoint, dRow: number, dCol: number): GridPoint;
  /** `reveal` is the cell to scroll into view: the focus by default. */
  select(anchor: GridPoint, focus?: GridPoint, reveal?: GridPoint): void;
  /**
   * Take a selection as it is, with its moving corner: a band stays a band. `reveal` scrolls
   * that cell into view.
   */
  setSelection(selection: GridSelection, focus: GridPoint, reveal?: GridPoint): void;
  selectAll(): void;
  zoomStep(direction: 1 | -1): void;
  setZoom(zoom: number): void;
  cycleSheet(direction: 1 | -1): void;
  undo(): void;
  redo(): void;
  beginEdit(text: string | undefined, mode: CellEditMode): void;
  clearValues(): void;
  toggleFormat(which: FormatToggle): void;
  structure(name: StructuralOpName): void;
  /** Escape on the grid: end a pending copy or cut. False when nothing waited. */
  escape(): boolean;
  /** The record of a Tab run (`tab-return.ts`): the row that Tab stays in, and Enter goes under. */
  readonly tabReturn?: TabReturn;
  /** Refuse Enter and Tab after typed text that the cell refused (`heldEntry`): true when refused. */
  holdsEntry(): boolean;
}

const TOGGLES: Readonly<Record<string, FormatToggle>> = { b: 'bold', i: 'italic', u: 'underline' };

const DIRECTIONS: Readonly<Record<string, readonly [number, number]>> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
};

/**
 * Enter and Tab keep the selection if it contains another visible cell. Otherwise, Enter
 * after a run of Tab moves starts in the first column of that run (tab-return.ts). The cell that
 * the selection moves on from is always `cell`: the start of the run is outside the selection.
 */
export function moveAfterCommit(
  host: GridKeyHost,
  cell: GridPoint,
  move: readonly [number, number],
  inRange: boolean
): void {
  const before = host.selection;
  if (inRange) {
    const dir = (move[0] || move[1]) < 0 ? -1 : 1;
    const next = cycleSelection(before, cell, move[1] !== 0, dir, host.hidden(), host.merges);
    if (next) {
      // A move to another range puts the focus on the new active cell.
      const focus = next.range === before.range ? host.focusCell : next.active;
      host.setSelection(next, focus, next.active);
      return;
    }
  }
  const to = moveTarget(host, cell, move, inRange);
  host.select(to ?? cell);
  host.tabReturn?.moved(before, cell, to, host.selection, move, inRange);
}

/**
 * The cell that `move` goes to from `cell`, or null when no row or column shows there: the active
 * cell then stays. In a run of Tab moves, the move starts in the row of the record
 * (`TabReturn.origin`), and `cell` can be in another row.
 */
function moveTarget(
  host: GridKeyHost,
  cell: GridPoint,
  move: readonly [number, number],
  inRange: boolean
): GridPoint | null {
  const hidden = host.hidden();
  const from = host.tabReturn?.origin(host.selection, cell, move, inRange) ?? cell;
  const to = landing(from, step(from, move[0], move[1], host.merges, hidden), hidden);
  return samePoint(from, to) ? null : to;
}

/** Whether a key types text: one character, with no modifier that makes it a shortcut. */
function typesText(e: KeyboardEvent): boolean {
  if (e.metaKey || (e.ctrlKey && !e.altKey)) return false;
  return [...e.key].length === 1;
}

/** The first cell that can show: a hidden first row or column takes no selection. */
function firstShown(hidden: HiddenLines): GridPoint {
  return {
    row: nearestShown(hidden, 'row', 0) ?? hidden.firstRow ?? 0,
    col: nearestShown(hidden, 'col', 0) ?? hidden.firstCol ?? 0,
  };
}

/**
 * Select `to` (`landing`), or with `extend` move the moving corner of the selection there, and
 * scroll `reveal` into view: the selected cell or the corner by default. The corner is no active
 * cell, so it can stay in a hidden row or column: a key along the other axis then keeps the range.
 */
function goTo(host: GridKeyHost, to: GridPoint, extend: boolean, reveal?: GridPoint): void {
  const sel = host.selection;
  if (!extend) {
    const at = landing(sel.active, to, host.hidden());
    return host.select(at, undefined, reveal ?? at);
  }
  reveal ??= to;
  // A band of whole rows or columns extends as a band, as a drag over the headings does, so
  // Mod+- still deletes the extended rows or columns.
  const extended = selectionBand(sel);
  if (!extended) return host.setSelection(extendTo(sel, to, host.merges), to, reveal);
  const rows = extended === 'rows';
  const next = selectBand(
    sel.sheetIndex,
    extended,
    rows ? sel.anchor.row : sel.anchor.col,
    rows ? to.row : to.col
  );
  // The active cell stays while the band holds it, as `extendTo` keeps it.
  const active = holds(next.range, sel.active) ? sel.active : sel.anchor;
  const range = { ...withActiveRange(sel, next.range), active, anchor: sel.anchor };
  host.setSelection(range, to, reveal);
}

/**
 * Mod+Home: go to the first cell, and show the start of the sheet. A frozen band (a frozen
 * `x:pane`, `CT_Pane`, ECMA-376 Part 1, 18.3.1.66) holds the first cell and never scrolls, so a
 * reveal of that cell leaves the other pane where it was. The standard states no keys, so this
 * is a rule of the editor: the reveal is the first cell of the pane that scrolls. With no band,
 * that is the first cell of the sheet.
 */
function goToStart(host: GridKeyHost, extend: boolean): void {
  const hidden = host.hidden();
  const to = firstShown(hidden);
  goTo(host, to, extend, { row: hidden.bodyRow ?? to.row, col: hidden.bodyCol ?? to.col });
}

/** Act on one keydown of the grid. */
export function handleGridKey(host: GridKeyHost, e: KeyboardEvent, grid: EventTarget): void {
  if (e.target !== grid) return;
  const mod = e.ctrlKey || e.metaKey;
  const done = () => e.preventDefault();
  const history = historyShortcutOf(e);
  if (history) {
    done();
    if (history === 'undo') host.undo();
    else host.redo();
    return;
  }
  const toggle = mod && !e.altKey && !e.shiftKey ? e.key.toLowerCase() : '';
  if (Object.hasOwn(TOGGLES, toggle)) return (done(), host.toggleFormat(TOGGLES[toggle]!));
  // On a selection of whole rows or columns, Mod+Shift+= (Mod++ where `+` needs no Shift)
  // inserts and Mod+- deletes them; on any other selection the keys zoom.
  const band = mod && !e.altKey ? selectionBand(host.selection) : null;
  if (band && (e.key === '+' || (e.shiftKey && e.key === '=')))
    return (done(), host.structure(band === 'rows' ? 'insertRows' : 'insertColumns'));
  if (band && !e.shiftKey && e.key === '-')
    return (done(), host.structure(band === 'rows' ? 'deleteRows' : 'deleteColumns'));
  if (mod && (e.key === '=' || e.key === '+')) return (done(), host.zoomStep(1));
  if (mod && e.key === '-') return (done(), host.zoomStep(-1));
  if (mod && e.key === '0') return (done(), host.setZoom(1));
  if (mod && (e.key === 'a' || e.key === 'A')) return (done(), host.selectAll());
  // Escape ends a pending copy or cut; with none, the key goes on to the page, and
  // `grid-exit.ts` arms the exit from the grid. An Escape that the page used, such as to close a
  // message, does nothing more here, and neither does a held Escape.
  if (e.key === 'Escape' && !mod && !e.altKey && !e.shiftKey) {
    if (!e.defaultPrevented && !e.repeat && host.escape()) done();
    return;
  }
  if (e.isComposing || e.key === 'Process' || e.keyCode === 229) {
    // An input method starts composing: open the editor and let the composition land in it.
    host.beginEdit('', 'enter');
    return;
  }
  if (e.key === ' ' && !e.altKey && e.shiftKey !== mod) {
    // Shift+Space selects the rows of the selection, Mod+Space its columns; neither types.
    done();
    const r = host.selection.range;
    const rows = e.shiftKey;
    const band = selectBand(
      host.selection.sheetIndex,
      rows ? 'rows' : 'columns',
      rows ? r.start.row : r.start.col,
      rows ? r.end.row : r.end.col
    );
    const keep = { active: host.selection.active, anchor: host.selection.anchor };
    // In a selection of several ranges, the band takes the place of the range of the active cell.
    return host.setSelection(
      { ...withActiveRange(host.selection, band.range), ...keep },
      host.focusCell
    );
  }
  if (typesText(e)) return (done(), host.beginEdit(e.key, 'enter'));
  if (e.key === 'F2') return (done(), host.beginEdit(undefined, 'edit'));
  if (e.key === 'Backspace') return (done(), host.beginEdit('', 'enter'));
  if (e.key === 'Delete') return (done(), host.clearValues());
  if (e.altKey && (e.key === 'PageDown' || e.key === 'PageUp'))
    return (done(), host.cycleSheet(e.key === 'PageDown' ? 1 : -1));
  const sel = host.selection;
  const from = e.shiftKey ? host.focusCell : sel.active;
  // End is always taken, also where the cell stays: the browser would scroll the grid to its
  // foot and leave the active cell behind.
  if (e.key === 'End' && !mod)
    return (done(), goTo(host, rowEnd(host.facts(), from, host.hidden()), e.shiftKey));
  if (e.key === 'Home' && mod) return (done(), goToStart(host, e.shiftKey));
  let to: GridPoint | null = null;
  let reveal: GridPoint | undefined;
  const dir = Object.hasOwn(DIRECTIONS, e.key) ? DIRECTIONS[e.key]! : null;
  if (dir) {
    to = mod
      ? host.dataEdge(from, dir[0], dir[1])
      : // Whole rows and columns do not grow over merged ranges, so their corner passes none.
        step(
          from,
          dir[0],
          dir[1],
          e.shiftKey && selectionBand(sel) ? [] : host.merges,
          host.hidden()
        );
  } else if (e.key === 'PageDown' || e.key === 'PageUp') {
    const dir = e.key === 'PageDown' ? 1 : -1;
    const target = Math.min(MAX_ROWS - 1, Math.max(0, from.row + host.pageRows * dir));
    const hidden = host.hidden();
    to = { row: nearestShown(hidden, 'row', target, dir) ?? target, col: from.col };
  } else if (e.key === 'Home') {
    // As Mod+Home does (`goToStart`), but for the columns only: the row is the row of the cell, so
    // the rows scroll only when that row is out of view.
    const hidden = host.hidden();
    to = { row: from.row, col: firstShown(hidden).col };
    reveal = { row: from.row, col: hidden.bodyCol ?? to.col };
  } else if (e.key === 'End' && mod) {
    const facts = host.facts();
    const hidden = host.hidden();
    const [row, col] = [Math.max(0, facts.lastRow), Math.max(0, facts.lastCol)];
    to = {
      row: nearestShown(hidden, 'row', row, -1) ?? row,
      col: nearestShown(hidden, 'col', col, -1) ?? col,
    };
  } else if (e.key === 'Tab' || e.key === 'Enter') {
    if (host.holdsEntry()) return done();
    const back = e.shiftKey;
    const next = cycleSelection(
      sel,
      sel.active,
      e.key === 'Tab',
      back ? -1 : 1,
      host.hidden(),
      host.merges
    );
    if (next) {
      // Inside a selection that shows another cell, the keys move the active cell and keep the
      // range; in a selection of several ranges, they go on to the next range.
      done();
      const focus = next.range === sel.range ? host.focusCell : next.active;
      host.setSelection(next, focus, next.active);
      return;
    }
    const d: [number, number] = e.key === 'Tab' ? [0, back ? -1 : 1] : [back ? -1 : 1, 0];
    const at = moveTarget(host, sel.active, d, true);
    // Tab at the first or last column leaves the grid: the browser moves the focus to the
    // previous or next control, so the grid is no keyboard trap (WCAG 2.1.2).
    if (e.key === 'Tab' && !at) return host.tabReturn?.end();
    done();
    host.select(at ?? sel.active);
    host.tabReturn?.moved(sel, sel.active, at, host.selection, d, true);
    return;
  }
  if (!to) return;
  done();
  goTo(host, to, e.shiftKey, reveal);
}
