// The hit geometry of the last paint of the grid, for a press between a commit and the next
// animation frame. A commit drops the layout, and the next frame paints the new revision. Until
// then the user still sees the last paint. So a press in that gap hit-tests the geometry of that
// paint, never no geometry (the press was lost, and the next key edited the cell that the commit
// moved to) and never a new layout (a taller row would move the cell under the pointer). The
// editor then selects that cell address with its current state: the cell (`x:c/@r`, `CT_Cell`,
// ECMA-376 Part 1, 18.3.1.4) becomes the active cell of the selection (`x:selection/@activeCell`,
// `CT_Selection`, Part 1, 18.3.1.78). The standard does not say when a consumer paints. The test
// `__tests__/press-after-commit.test.ts` holds this timing rule.
//
// The record holds only while the press names the cell address that the user saw. The surface,
// the sheet view (so the workbook and the sheet), the zoom, the fonts, and the number locale are
// those of the paint: a new surface, a workbook that closes or opens, a sheet change, a zoom, a
// font change, and a number locale change each drop it. Since the paint, each store change holds
// only ops that move no cell address (`keepsAddresses`). Any other change drops the record, and
// a press before the next paint selects nothing. The hit lookup needs no new layout or paint.
// After Enter or Tab moves the selection, the press also reuses the visible row information.
// A selection after a direct command can still read the row visibility of the new revision.
//
// A scroll also waits for the next frame to paint: a key that moves the selection past the edge
// of the window, or a scroll of the scroller. So while the record holds, a pointer event
// hit-tests it, also when the layout exists, never the layout at the new scroll.

import type { HistoryOp } from '../store/index.ts';
import type { PaintedGrid } from './grid-resize.ts';

/**
 * The store ops that change cell content, cell formats, or line sizes, and move no cell address:
 * the ops of a commit, of a clear, of a format, and of a resize, and the inverse ops of a row or
 * of the styles part. `restoreParts` is in `keepsAddresses`. An op that this list does not name
 * drops the record: a structural edit, a merge, and a sheet op.
 */
const KEEPS_ADDRESSES: ReadonlySet<string> = new Set([
  'setCellValue',
  'setCellFormatIndex',
  'applyFormat',
  'clearValues',
  'clearFormats',
  'setDimension',
  'setFullCalcOnLoad',
  'dropCalcChain',
  'setColumnWidth',
  'setColumnWidths',
  'setRowHeight',
  'setFittedRowHeights',
  'restoreRow',
  'restoreStyles',
]);

/** A store change, as `WorkbookDocumentStore.subscribe` gives it. */
export interface OpsChange {
  readonly ops: readonly HistoryOp[];
}

/**
 * Whether an op moves no cell address. The cell addresses (`x:c/@r`) and the merged ranges are in
 * the worksheet part. So a `restoreParts` that puts back no worksheet part moves none: the undo
 * of a text edit that created the shared string table removes that table, and puts back the
 * relationships of the workbook and the content types. The undo of a structural edit, of a
 * merge, and of a resize puts back a worksheet part, and a part kept as bytes is not read: each
 * of them drops the record.
 */
function keepsAddresses(op: HistoryOp): boolean {
  if (op.op !== 'restoreParts') return KEEPS_ADDRESSES.has(op.op);
  return op.parts.every(
    ({ part }) => part === null || (part.kind === 'xml' && part.xml.root.kind !== 'worksheet')
  );
}

/** The geometry of the last paint, and what it shows besides it. */
export class PaintedHit {
  #last: { readonly grid: PaintedGrid; readonly scene: readonly unknown[] } | null = null;

  /**
   * Keep the geometry of the paint that just ran, with its scene: the sheet view (so the workbook
   * and the sheet), the zoom, the fonts, and the number locale.
   */
  keep(grid: PaintedGrid | null, scene: readonly unknown[]): void {
    this.#last = grid ? { grid, scene } : null;
  }

  /** Follow a store change: an op that can move a cell address drops the record. */
  follow(change: OpsChange): void {
    if (!change.ops.every(keepsAddresses)) this.#last = null;
  }

  /** The workbook closed, another opened, or the surface unmounted. */
  forget(): void {
    this.#last = null;
  }

  /** The geometry of the last paint while its scene still shows, else null. */
  grid(scene: readonly unknown[]): PaintedGrid | null {
    const p = this.#last;
    if (!p || scene.length !== p.scene.length) return null;
    return scene.every((s, i) => s === p.scene[i]) ? p.grid : null;
  }
}
