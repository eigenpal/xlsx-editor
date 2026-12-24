// A pointer can extend, replace or resize a cell reference. Keep its first cell and sheet
// (ECMA-376 Part 1, 18.17.2.3) as the pointer moves. Only the editor commits the draft to
// x:f (CT_CellFormula, 18.3.1.40). See the formula draft and reference tests for the gestures.

import type { GridPoint } from '../contracts/index.ts';
import type { CellEditing } from './cell-editing.ts';
import type { Draft, LiveReference } from './formula-draft-history.ts';
import { startDrag, type FormulaDrag } from './formula-drag.ts';
import { gripEdge, nudged, withCaret } from './formula-edge.ts';
import type { FormulaHover } from './formula-hover.ts';
import type { FormulaReference } from './formula-point.ts';
import { refusePress, type PressBase } from './formula-press.ts';
import { pointDraft } from './formula-repeats.ts';
import type { GridPointer } from './grid-pointer.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { hitIn, seenGrid, type ClientPoint, type Hit } from './painted-hit.ts';
import type { FirstPick } from './pick-press.ts';
import { pickedRange, sameCell, selectCell } from './selection.ts';

/** The corner of the sheet gives its first cell. */
export function pickAt(grid: PaintedGrid | null | undefined, at: ClientPoint) {
  return grid ? { cell: { row: 0, col: 0 }, ...hitIn(seenGrid(grid), at) } : null;
}

/** A grip resizes one reference. It never takes a press that changes a group. */
export function beginEdge(
  e: PointerEvent,
  pointer: GridPointer,
  field: HTMLTextAreaElement,
  before: Draft,
  live: LiveReference | null,
  hover: FormulaHover,
  list: readonly FormulaReference[]
): FormulaDrag | null {
  const grid = pointer.seen;
  if (!grid) return null;
  const at = hover.pressed(e, grid);
  if (!at) return null;
  const { start, end, range } = list[at.index]!;
  const { edge, anchor } = gripEdge(seenGrid(grid), e, at, range);
  const base = { text: before.text, start, end };
  const { state } = pointer;
  pointer.leave();
  pointer.picks.hold(nudged(edge, e));
  return startDrag(e, grid.map, {
    field,
    before,
    live,
    base,
    anchor,
    edge,
    state,
    cell: edge.corner,
  });
}

/** Start a drag or report a refused press. A null result leaves the press to the grid. */
export function beginPick(
  e: PointerEvent,
  pointer: GridPointer,
  edits: CellEditing,
  field: HTMLTextAreaElement,
  before: Draft,
  live: LiveReference | null,
  first: FirstPick | undefined,
  baseAt: (cell: GridPoint, kind: Hit['kind']) => PressBase
): FormulaDrag | 'refused' | null {
  const grid = pointer.seen;
  const hit = first ? { kind: 'cells' as const, cell: first.cell } : pickAt(grid, e);
  if (!grid || !hit) return null;
  const { cell } = hit;
  const { target, merges, home } = edits;
  const pressed = selectCell(target?.sheet ?? 0, cell, merges);
  let anchor = pressed.active;
  const base = baseAt(anchor, hit.kind);
  if (!base) return null;
  pointer.leave();
  if (!first) pointer.picks.start(e, pressed, hit.kind !== 'cells', before);
  if (typeof base === 'string') {
    refusePress(edits, base);
    return 'refused';
  }
  // Shift extends on the sheet of the anchor only.
  if (base.from) anchor = base.from;
  else if (
    e.shiftKey &&
    live &&
    target &&
    live.sheet === target.entry.partName &&
    pointDraft(
      base,
      pickedRange(live.anchor, anchor, merges),
      target.entry.name,
      undefined,
      home?.name
    )
  )
    anchor = live.anchor;
  // A write can clear a message. Keep the grid still until the user releases the pointer.
  if (e.pointerType !== 'touch') pointer.picks.hold(e, first?.seen);
  return startDrag(e, grid.map, { field, before, live, base, anchor, state: pointer.state, cell });
}

/** One position of a drag, always relative to the text at the press. */
export function nextPick(drag: FormulaDrag, cell: GridPoint, edits: CellEditing) {
  const { base, anchor, edge } = drag;
  const { target, home, merges } = edits;
  if (!target) return null;
  const moving = selectCell(0, cell, merges).active;
  // An edge that comes back to its place gives the text of the user, also D14:D5.
  const next =
    edge && sameCell(cell, edge.corner)
      ? base
      : pointDraft(
          base,
          pickedRange(anchor, moving, merges),
          target.entry.name,
          moving,
          home?.name
        );
  if (!next) return null;
  const { text } = next;
  const end = next.end + (base.after ?? 0);
  const to = edge ? withCaret(drag.before, base, next) : { text, start: end, end };
  const words = text.slice(next.start, next.end).replaceAll('$', '');
  const last = { text, caret: to.end, base, anchor, sheet: target.entry.partName, also: next.also };
  return { to, words, last };
}
