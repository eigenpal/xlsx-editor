// What the mouse is over while a formula is open (`formula-draft.ts`), with no button down: the edge
// of a reference that a drag resizes (`formula-edge.ts`), or the cells that a press writes in the
// formula. An edge comes first, as a press there takes it. The grid shows one of the two.
//
// A cell reference designates cells of a worksheet (ECMA-376 Part 1, 18.17.2.3). The standard does
// not say what an editor shows for a pointer: the tests `__tests__/formula-draft.test.ts` and
// `__tests__/formula-edge.test.ts` hold these rules.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import type { Draft } from './formula-draft-history.ts';
import { edgeAt, type FormulaEdge } from './formula-edge.ts';
import type { FormulaReference } from './formula-point.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { hitIn, seenGrid, type ClientPoint } from './painted-hit.ts';
import { sameCell, selectCell, type Merges } from './selection.ts';

/** What the hover reads of the open formula. */
interface FormulaHoverHost {
  /** The painted grid that the user sees, or none. */
  grid(): PaintedGrid | null | undefined;
  /** The draft that a press writes in, or null, also during a drag. */
  draft(): Draft | null;
  /** The references of an open edit on the shown sheet. A stored formula has no edge to take. */
  references(): readonly FormulaReference[];
  /** The index of the reference with the strong outline, or null. */
  strong(): number | null;
  /** Whether a press at `cell` writes a reference in `draft`. */
  takes(draft: Draft, cell: GridPoint): boolean;
  merges(): Merges;
}

/** Whether a pointer event can take an edge: a mouse or a pen, with no modifier key. */
const takesEdges = (e: PointerEvent): boolean =>
  e.pointerType !== 'touch' && !(e.shiftKey || e.altKey || e.ctrlKey || e.metaKey);

/** The hover of the open formula of one editor. */
export class FormulaHover {
  readonly #host: FormulaHoverHost;
  /** The last place of the pointer over the grid, and whether it can take an edge. */
  #at: (ClientPoint & { readonly edges: boolean }) | null = null;
  #range: GridRange | null = null;
  #edge: FormulaEdge | null = null;
  /** The last answer of `#rangeAt`, for the same draft and cell. */
  #known: (Draft & { readonly cell: GridPoint; readonly range: GridRange | null }) | null = null;

  constructor(host: FormulaHoverHost) {
    this.#host = host;
  }

  /** The cells that a press writes, with their merged range, or null. */
  get range(): GridRange | null {
    return this.#range;
  }

  get edge(): FormulaEdge | null {
    return this.#edge;
  }

  /** The pointer moved to `e`, or left the grid. Returns whether it is over something else. */
  move(e: PointerEvent | null): boolean {
    this.#at = e && { clientX: e.clientX, clientY: e.clientY, edges: takesEdges(e) };
    const [was, edge] = [this.#range, this.#edge];
    this.read();
    const now = this.#range;
    const same = was === now || (!!was && !!now && sameCell(was.start, now.start));
    const { index, row, col } = this.#edge ?? {};
    return !same || edge?.index !== index || edge?.row !== row || edge?.col !== col;
  }

  /** Look again: the draft, the paint, or the view changed. */
  read(): void {
    const grid = this.#at && this.#host.grid();
    const draft = grid ? this.#host.draft() : null;
    this.#edge = this.#range = null;
    if (!this.#at || !grid || !draft) return;
    this.#edge = this.#at.edges ? this.#edgeAt(this.#at, grid) : null;
    if (!this.#edge) this.#range = this.#rangeAt(draft, grid, this.#at);
  }

  /** The edge that the press `e` takes, or null. */
  pressed(e: PointerEvent, grid: PaintedGrid): FormulaEdge | null {
    return takesEdges(e) ? this.#edgeAt(e, grid) : null;
  }

  /** The draft, the merged ranges, or the refusal changed: ask again for the same cell. */
  forget(): void {
    this.#known = null;
  }

  /** A press starts, or no formula is open: nothing is under the pointer until it moves. */
  clear(): void {
    this.#at = this.#range = this.#edge = null;
  }

  #edgeAt(at: ClientPoint, grid: PaintedGrid): FormulaEdge | null {
    return edgeAt(seenGrid(grid), at, this.#host.references(), this.#host.strong());
  }

  #rangeAt(draft: Draft, grid: PaintedGrid, at: ClientPoint): GridRange | null {
    const hit = hitIn(seenGrid(grid), at);
    if (hit.kind !== 'cells') return null;
    const { text, start, end } = draft;
    const last = this.#known;
    // A move inside one cell reads the draft and the merged ranges once.
    if (last?.text === text && last.start === start && last.end === end)
      if (sameCell(last.cell, hit.cell)) return last.range;
    const range = this.#host.takes(draft, hit.cell)
      ? selectCell(0, hit.cell, this.#host.merges()).range
      : null;
    this.#known = { text, start, end, cell: hit.cell, range };
    return range;
  }
}
