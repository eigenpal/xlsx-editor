// Unshare a shared formula before an edit overwrites its master cell (design D4).
//
// A shared formula keeps its text in one master cell (`x:f/@t="shared"` with `@ref` and `@si`).
// In `CT_CellFormula` (sml.xsd), `@t` is an `ST_CellFormulaType`, `@ref` an `ST_Ref`, and `@si`
// an `xsd:unsignedInt`.
// Each child cell names the master by `@si` and holds no text: its formula is the master's text
// moved by the child's offset. An edit that overwrites or clears the master would leave the
// children without a definition, so the store first writes each child as its own formula, with
// the tokenizer, and keeps each child's cached value. When the tokenizer cannot read the master
// text, or a moved reference leaves the grid, the edit is refused: a save never writes a child
// whose master is gone.
//
// Several masters are unshared in one pass over the cells: each child finds its master by `@si`.
//
// A child and its master match by the number of `@si` (`sharedIndexKey`: `00`, `+0` and ` 0 `
// are group 0), never by its text. The unshare refuses whatever leaves a group in doubt, before
// any write, so no cell outside the group changes and no child keeps a master that is gone:
// - a shared formula on the sheet whose `@si` is not an `unsignedInt`, which could belong to any
//   group, and two masters of one group (18.3.1.40: master ranges do not overlap);
// - a master whose `x:f` holds an element: `ST_Formula` (18.18.35) is text only, so such content
//   is Markup Compatibility content (ECMA-376 Part 3, 7.3, 7.5), and its text is not one formula;
// - a child whose `x:f` holds an element, which the rewrite of the child would drop;
// - a child inside Markup Compatibility content in its cell (`wrappedSharedChildren`), which the
//   rewrite reads no `x:f` of.

import type { Element, Node, XmlPart } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { formatCellRef, parseCellRef } from '../cell-ref.ts';
import { sheetIndex, type CellEntry } from '../workbook/sheet-index.ts';
import { tokenizeFormula, type FormulaToken } from '../formula/tokenizer.ts';
import { formatTokens, moveFormula } from '../formula/format.ts';
import { decodeXstring, encodeXstring } from '../workbook/xstring.ts';
import { wrappedSharedChildren } from '../workbook/cell-formula.ts';
import { formulaHoldsElement, sharedIndexKey, sharedKeyOf } from '../workbook/shared-index.ts';
import {
  childIndex,
  IdSource,
  smlElement,
  textNode,
  withChild,
  withNamespacesOf,
} from './tree-edit.ts';
import type { HistoryOp, OpRejection } from './ops.ts';

/** Whether a cell is the master of a shared formula. */
export function isSharedMaster(cell: Element): boolean {
  const f = child(cell, 'x:f');
  return attr(f, 't') === 'shared' && attr(f, 'ref') !== undefined;
}

/** The shared formula groups of a worksheet, by group key (`sharedIndexKey`). */
interface SharedGroups {
  /** The first master of each group, in cell order. */
  readonly masters: ReadonlyMap<string, CellEntry>;
  /** The groups with more than one master. */
  readonly twoMasters: ReadonlySet<string>;
  /** The first cell with a direct shared `x:f` whose `@si` is not an `unsignedInt`. */
  readonly badIndex: CellEntry | undefined;
  /** The first direct child of each group whose `x:f` holds an element. */
  readonly heldContent: ReadonlyMap<string, CellEntry>;
  /** The cells with a wrapped child of each group (`wrappedSharedChildren`). */
  readonly wrapped: ReadonlyMap<string, readonly CellEntry[]>;
  /** The first cell with a wrapped shared child whose `@si` is not an `unsignedInt`. */
  readonly wrappedBadIndex: CellEntry | undefined;
}

const groupMaps = new WeakMap<XmlPart, SharedGroups>();

/**
 * The shared formula groups of a worksheet, read in one pass over the cells of the sheet index
 * and kept with the part. A sheet with wrapped rows refuses every edit before it comes here.
 */
function sharedGroups(part: XmlPart): SharedGroups {
  const kept = groupMaps.get(part);
  if (kept) return kept;
  const masters = new Map<string, CellEntry>();
  const twoMasters = new Set<string>();
  const heldContent = new Map<string, CellEntry>();
  const wrapped = new Map<string, CellEntry[]>();
  let badIndex: CellEntry | undefined;
  let wrappedBadIndex: CellEntry | undefined;
  for (const entry of sheetIndex(part).cells.values()) {
    const f = child(entry.el, 'x:f');
    const si = attr(f, 'si');
    // A cell is shared only when `@si` is used and `@t` is `shared` (18.3.1.40).
    if (attr(f, 't') === 'shared' && si !== undefined) {
      const key = sharedIndexKey(si);
      if (key === undefined) badIndex ??= entry;
      else if (attr(f, 'ref') !== undefined) {
        if (masters.has(key)) twoMasters.add(key);
        else masters.set(key, entry);
      } else if (formulaHoldsElement(f) && !heldContent.has(key)) heldContent.set(key, entry);
    }
    for (const s of wrappedSharedChildren(entry.el)) {
      const key = sharedIndexKey(s);
      if (key === undefined) {
        wrappedBadIndex ??= entry;
        continue;
      }
      const list = wrapped.get(key);
      if (list) list.push(entry);
      else wrapped.set(key, [entry]);
    }
  }
  const groups = { masters, twoMasters, badIndex, heldContent, wrapped, wrappedBadIndex };
  groupMaps.set(part, groups);
  return groups;
}

/**
 * The subject of a refusal for a cell of a formula range: the range `ref` (a master's `@ref`) as
 * the reader reads it, when it holds the cell, so the message names the whole range. Else the
 * cell. A shared child that blocks its master gets the master's range, which holds both cells.
 */
export function formulaRangeSubject(
  sheet: string,
  ref: string | undefined,
  cell: { readonly row: number; readonly col: number }
): string {
  const [a, b = a] = (ref ?? '').split(':');
  const from = parseCellRef(a!);
  const to = parseCellRef(b!);
  const holds =
    from &&
    to &&
    cell.row >= from.row &&
    cell.row <= to.row &&
    cell.col >= from.col &&
    cell.col <= to.col;
  if (!holds) return `${sheet}!${formatCellRef(cell)}`;
  const one = from.row === to.row && from.col === to.col;
  return one
    ? `${sheet}!${formatCellRef(from)}`
    : `${sheet}!${formatCellRef(from)}:${formatCellRef(to)}`;
}

const masterRange = (master: CellEntry): string | undefined => attr(child(master.el, 'x:f'), 'ref');

/**
 * The formula text of a cell, as a formula bar shows it without `=`: the text of `x:f`, or for
 * a shared formula child, the master's text moved by the child's offset. Undefined when the
 * cell has no formula, or the child's master text cannot be read. `f` is the cell's direct
 * `x:f` by default; the formula bar passes the `x:f` of a wrapper branch (`wrappedFormula`), so
 * a wrapped shared child shows the formula of its direct master too.
 */
export function sharedFormulaText(
  part: XmlPart,
  entry: CellEntry,
  f: Element | undefined = child(entry.el, 'x:f')
): string | undefined {
  if (!f) return undefined;
  // A shared child uses its master's text even when the child has text of
  // its own (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). Return the stored
  // form here. Move references in decoded ST_Formula (18.18.35) and escape
  // only the result (ST_Xstring, 22.9.2.19).
  if (attr(f, 't') !== 'shared' || attr(f, 'si') === undefined || attr(f, 'ref') !== undefined) {
    if (formulaHoldsElement(f)) return undefined;
    const own = textOf(f);
    return own.length > 0 ? own : undefined;
  }
  const key = sharedKeyOf(f);
  const groups = sharedGroups(part);
  const master = key === undefined ? undefined : groups.masters.get(key);
  // A group in doubt, or a master text that is not one formula, shows no text.
  if (!master || groups.twoMasters.has(key!)) return undefined;
  const mf = child(master.el, 'x:f');
  if (formulaHoldsElement(mf)) return undefined;
  const moved = moveFormula(decodeXstring(textOf(mf)), {
    rows: entry.row - master.row,
    cols: entry.col - master.col,
  });
  return moved.ok ? encodeXstring(moved.text) : undefined;
}

/** The tokenizer result of each master `x:f`. The tree is immutable, so an element keeps it. */
const masterTokens = new WeakMap<Element, ReturnType<typeof tokenizeFormula>>();

function tokensOf(f: Element): ReturnType<typeof tokenizeFormula> {
  let read = masterTokens.get(f);
  if (!read) masterTokens.set(f, (read = tokenizeFormula(decodeXstring(textOf(f)))));
  return read;
}

/** The formula tokens of each shared master, by group key (`sharedIndexKey`). */
type SharedTokens = Map<string, { master: CellEntry; tokens: readonly FormulaToken[] }>;

/**
 * The formula tokens of shared masters by group key, or the refusal of their unshare: any group
 * in doubt or any content that the rewrite would drop (the list at the top of this file), or a
 * master whose formula text cannot be read. A master with no `@si` is no shared formula
 * (18.3.1.40) and has no children. The unshare and the clear state of the toolbar
 * (`clearRangeBlocker`) read this one check.
 */
function readMasters(
  part: XmlPart,
  sheet: string,
  masters: readonly CellEntry[]
): SharedTokens | OpRejection {
  const bySi: SharedTokens = new Map();
  // The groups are read only for a master with `@si`: the toolbar state asks on each publish,
  // mostly for ranges with no master, and such a check reads no cell.
  let groups: SharedGroups | undefined;
  for (const master of masters) {
    const f = child(master.el, 'x:f')!;
    const key = sharedKeyOf(f);
    const refuse = (cause: CellEntry, detail: string, unreadable = false): OpRejection => ({
      code: 'shared-formula',
      detail,
      // The range that holds the cause, so the message names the cells that the edit meets.
      subject: formulaRangeSubject(sheet, masterRange(master), cause),
      causeCell: `${sheet}!${formatCellRef(cause)}`,
      ...(unreadable ? { causeUnreadable: true } : {}),
      masterCell: `${sheet}!${formatCellRef(master)}`,
    });
    const at = formatCellRef(master);
    if (attr(f, 'si') === undefined) continue;
    groups ??= sharedGroups(part);
    if (key === undefined)
      return refuse(master, `${at} holds a shared formula whose group index cannot be read`, true);
    if (groups.badIndex)
      return refuse(
        groups.badIndex,
        `${formatCellRef(groups.badIndex)} holds a shared formula whose group index cannot be read, so the children of ${at} are not known`
      );
    if (groups.wrappedBadIndex)
      return refuse(
        groups.wrappedBadIndex,
        `${formatCellRef(groups.wrappedBadIndex)} holds a shared formula inside markup compatibility content whose group index cannot be read, so the children of ${at} are not known`
      );
    if (groups.twoMasters.has(key))
      return refuse(master, `${at} is one of two masters of shared formula ${key}`);
    if (formulaHoldsElement(f))
      return refuse(
        master,
        `${at} holds a shared formula whose text is inside markup compatibility content`,
        true
      );
    // The rewrite reads only a direct `x:f`, so it cannot rewrite a wrapped child.
    const wrapped = groups.wrapped.get(key)?.find((e) => e.el !== master.el);
    if (wrapped)
      return refuse(
        wrapped,
        `${at} is a shared formula master with the child ${formatCellRef(wrapped)} inside markup compatibility content`
      );
    const held = groups.heldContent.get(key);
    if (held)
      return refuse(
        held,
        `${at} is a shared formula master with the child ${formatCellRef(held)}, whose formula holds markup compatibility content that a rewrite would drop`
      );
    // The toolbar state reads this check on each publish, so each master is read once.
    const read = tokensOf(f);
    if (!read.ok)
      return refuse(
        master,
        `${at} holds a shared formula whose text cannot be read (${read.problem} at ${read.at})`,
        true
      );
    if (!bySi.has(key)) bySi.set(key, { master, tokens: read.tokens });
  }
  return bySi;
}

/** Why the shared masters `masters` cannot unshare (`readMasters`), or undefined. */
export function unshareBlocker(
  part: XmlPart,
  sheet: string,
  masters: readonly CellEntry[]
): OpRejection | undefined {
  const read = readMasters(part, sheet, masters);
  return 'code' in read ? read : undefined;
}

/**
 * The worksheet part with every child of the shared formulas whose masters are `masters`
 * written as its own formula, and the ops that restore the rows it changed. The master cells do
 * not change: the edit that follows replaces them. One pass over the cells.
 */
export function unshareChildren(
  part: XmlPart,
  sheet: string,
  masters: readonly CellEntry[]
): { readonly part: XmlPart; readonly inverse: readonly HistoryOp[] } | OpRejection {
  if (masters.length === 0) return { part, inverse: [] };
  const read = readMasters(part, sheet, masters);
  if ('code' in read) return read;
  const bySi = read;
  const ids = new IdSource(part);
  // New cells by their row element, in document order.
  const rows = new Map<Element, { row: number; cells: Map<Element, Element> }>();
  const index = sheetIndex(part);
  // The cells in document order, with no copy of the keys (`SheetIndex.cells`).
  for (const entry of index.cells.values()) {
    const cf = child(entry.el, 'x:f');
    if (!cf || attr(cf, 't') !== 'shared' || attr(cf, 'ref') !== undefined) continue;
    const key = sharedKeyOf(cf);
    const shared = key === undefined ? undefined : bySi.get(key);
    if (!shared || shared.master === entry) continue;
    const { master, tokens } = shared;
    const moved = formatTokens(tokens, {
      rows: entry.row - master.row,
      cols: entry.col - master.col,
    });
    if (!moved.ok)
      return {
        code: 'shared-formula',
        detail: `${formatCellRef(entry)}: the shared formula of ${formatCellRef(master)} moves out of the grid`,
        subject: formulaRangeSubject(sheet, masterRange(master), entry),
        causeCell: `${sheet}!${formatCellRef(entry)}`,
        masterCell: `${sheet}!${formatCellRef(master)}`,
      };
    const keep = cf.attrs.filter(
      (a) => !(a.ns === '' && (a.local === 't' || a.local === 'si' || a.local === 'ref'))
    );
    const own = smlElement(ids, 'f', 'cell', keep, [textNode(ids, encodeXstring(moved.text))]);
    const cell = withChild(entry.el, childIndex(entry.el, cf), {
      ...withNamespacesOf(cf, own),
      id: cf.id,
    });
    let group = rows.get(entry.rowEl);
    if (!group) rows.set(entry.rowEl, (group = { row: entry.row, cells: new Map() }));
    group.cells.set(entry.el, cell);
  }
  const sheetData = child(part.root, 'x:sheetData')!;
  // One pass over the rows of `x:sheetData`: each changed row is found by identity, not by a
  // search of the row list, so the cost grows with the rows, not with the rows times the
  // changed rows.
  const inverse: HistoryOp[] = [];
  const children: Node[] = sheetData.children.map((rowEl) => {
    const group = rowEl.type === 'element' ? rows.get(rowEl) : undefined;
    if (!group || rowEl.type !== 'element') return rowEl;
    inverse.push({ op: 'restoreRow', sheet, row: group.row + 1, node: rowEl });
    return {
      ...rowEl,
      children: rowEl.children.map((n) => (n.type === 'element' ? (group.cells.get(n) ?? n) : n)),
    };
  });
  const root = withChild(part.root, childIndex(part.root, sheetData), { ...sheetData, children });
  return { part: { partName: part.partName, root, nextId: ids.next }, inverse };
}
