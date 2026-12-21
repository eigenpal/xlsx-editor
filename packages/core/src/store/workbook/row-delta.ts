// The changed rows between two revisions of one worksheet part (change
// `workbook-action-performance`, task 2.2). A typed update point that rebuilds `x:sheetData`
// (`withSheetData` in `store/cells.ts`) records which `x:row` elements it replaced, inserted or
// removed. A reader of the next revision can then update its answer from the answer of the
// previous revision and the changed rows, and not read every row again.
//
// `x:sheetData` (`CT_SheetData`, ECMA-376 Part 1, 18.3.1.80) holds the `x:row` elements
// (`CT_Row`, 18.3.1.73) in row order. A row is identified by its `@r` (`xsd:unsignedInt`), or by
// its place after the row before it when it has no `@r`. Tree nodes are immutable
// (`package/tree.ts`): an edit makes new nodes on the changed path and shares every other node
// by reference. So a row that the record does not list is the same element in both revisions.
//
// A record never keeps a revision alive. It is keyed weakly by the next `x:sheetData` element,
// and it holds the previous part and the previous `x:sheetData` element only through a `WeakRef`.
// A record covers one step: no record refers to another, so records form no chain. The changed
// row elements themselves are held, as the inverse ops of the same edit hold them.
//
// A lookup verifies the record against both `x:sheetData` elements: each listed element must be
// at its recorded place, the places must keep the order of the rows, and the child count must
// differ by the inserted rows less the removed rows. A failed check, a released revision or a
// part with no record is a miss with its reason, and the reader rebuilds its answer exactly.
// Because a released previous revision is a miss, a reader that must count its work exactly
// reads the delta while the previous revision is still reachable: inside the transaction, or at
// the update point (`sheet-index.ts` derives the next index there).

import type { Element, XmlPart } from '../package/tree.ts';
import { child } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { MAX_ROWS } from '../cell-ref.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** One changed `x:row` of a worksheet part. */
export interface RowChange {
  /** The 1-based row number. */
  readonly row: number;
  /** The `x:row` element before the edit. Absent: the edit inserted the row. */
  readonly before?: Element;
  /** The `x:row` element after the edit. Absent: the edit removed the row. */
  readonly after?: Element;
  /** The place of `before` among the children of the previous `x:sheetData`. */
  readonly beforeAt?: number;
  /** The place of `after` among the children of the next `x:sheetData`. */
  readonly afterAt?: number;
}

/** The changed rows between two revisions of one worksheet part. */
export interface RowDelta {
  /** The previous revision of the part. */
  readonly previous: XmlPart;
  /** The `x:sheetData` of the previous revision. */
  readonly previousSheetData: Element;
  /** The `x:sheetData` of the next revision. */
  readonly sheetData: Element;
  /**
   * The changed rows, ascending by row, one entry for each row. Every other child of the two
   * `x:sheetData` elements is the same node in both revisions.
   */
  readonly changes: readonly RowChange[];
}

/** Why a part has no delta. */
export type RowDeltaMiss =
  /** No typed update point recorded the rows of the part. */
  | 'no-record'
  /** The previous revision is no longer reachable. */
  | 'released'
  /** The record does not match the two `x:sheetData` elements. */
  | 'not-verified';

/** One row that an update point changed, with its places. `null`: no element. */
export interface RowEdit {
  readonly row: number;
  readonly before: Element | null;
  readonly after: Element | null;
  readonly beforeAt?: number;
  readonly afterAt?: number;
}

interface Record {
  readonly previous: WeakRef<XmlPart>;
  readonly previousSheetData: WeakRef<Element>;
  readonly changes: readonly RowChange[] | undefined;
  /** The result of the first verification, which depends only on immutable nodes. */
  verified?: boolean;
}

const records = new WeakMap<Element, Record>();

const isRow = (n: Element): boolean => n.kind === 'row' && n.ns === NS.x && n.local === 'row';

/** The changes of `edits`, ascending by row, or undefined when two edits name one row. */
function normalized(edits: readonly RowEdit[]): RowChange[] | undefined {
  const out: RowChange[] = [];
  for (const e of edits) {
    if (!Number.isInteger(e.row) || e.row < 1 || e.row > MAX_ROWS) return undefined;
    if (e.before === e.after) continue;
    out.push({
      row: e.row,
      ...(e.before ? { before: e.before, beforeAt: e.beforeAt } : {}),
      ...(e.after ? { after: e.after, afterAt: e.afterAt } : {}),
    });
  }
  out.sort((a, b) => a.row - b.row);
  for (let i = 1; i < out.length; i += 1) if (out[i]!.row === out[i - 1]!.row) return undefined;
  return out;
}

/**
 * @internal Records the rows that an update point changed when it made `nextSheetData` from the
 * `x:sheetData` of `previous`. Edits that name one row twice, or a row outside the grid, record
 * a record that fails its verification, so a reader rebuilds. Call it only from a typed update
 * point that knows every row it changed.
 */
export function recordRowDelta(
  previous: XmlPart,
  previousSheetData: Element,
  nextSheetData: Element,
  edits: readonly RowEdit[]
): void {
  if (previousSheetData === nextSheetData) return;
  const changes = normalized(edits);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('rowDeltaRecords');
    countWork('rowDeltaChanges', changes?.length ?? 0);
  }
  records.set(nextSheetData, {
    previous: new WeakRef(previous),
    previousSheetData: new WeakRef(previousSheetData),
    changes,
  });
}

/** Whether `changes` match the two `x:sheetData` elements. The cost is in the changed rows. */
function verify(prev: Element, next: Element, changes: readonly RowChange[]): boolean {
  let lastBefore = -1;
  let lastAfter = -1;
  let added = 0;
  for (const c of changes) {
    if (c.before) {
      const at = c.beforeAt;
      if (at === undefined || at <= lastBefore || prev.children[at] !== c.before) return false;
      lastBefore = at;
      added -= 1;
    }
    if (c.after) {
      const at = c.afterAt;
      if (at === undefined || at <= lastAfter || next.children[at] !== c.after) return false;
      if (!isRow(c.after)) return false;
      lastAfter = at;
      added += 1;
    }
  }
  return next.children.length === prev.children.length + added;
}

/** The `x:sheetData` of a worksheet part, or undefined. */
export function sheetDataOf(part: XmlPart): Element | undefined {
  return part.root.kind === 'worksheet' ? child(part.root, 'x:sheetData') : undefined;
}

/**
 * The delta of the part whose `x:sheetData` is `sheetData`, or the reason for a miss. The same
 * lookup as {@link rowDeltaOf}, for a reader that holds the element and not the part.
 */
export function rowDeltaOfSheetData(
  sheetData: Element
): RowDelta | { readonly miss: RowDeltaMiss } {
  const record = records.get(sheetData);
  if (!record) return { miss: 'no-record' };
  const previous = record.previous.deref();
  const previousSheetData = record.previousSheetData.deref();
  if (!previous || !previousSheetData) return { miss: 'released' };
  if (record.verified === undefined)
    record.verified =
      record.changes !== undefined &&
      sheetDataOf(previous) === previousSheetData &&
      verify(previousSheetData, sheetData, record.changes);
  if (!record.verified) return { miss: 'not-verified' };
  return { previous, previousSheetData, sheetData, changes: record.changes! };
}

/** The delta that made `next`, or the reason for a miss. On a miss, rebuild exactly. */
export function rowDeltaOf(next: XmlPart): RowDelta | { readonly miss: RowDeltaMiss } {
  const sheetData = sheetDataOf(next);
  return sheetData ? rowDeltaOfSheetData(sheetData) : { miss: 'no-record' };
}

/** The delta that made `next`, or undefined. On undefined, rebuild exactly. */
export function getRowDelta(next: XmlPart): RowDelta | undefined {
  const delta = rowDeltaOf(next);
  return 'miss' in delta ? undefined : delta;
}
