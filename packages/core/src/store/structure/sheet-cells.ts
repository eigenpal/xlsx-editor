// The cells of one worksheet under a structural edit (design D4): the rows and cells of the
// edited sheet move, and the formula text of every sheet moves its references.
//
// - Rows and cells: only the elements that exist are read (design D2); nothing iterates the
//   grid. A moved row and every cell of it get an explicit `@r`. Cells that the edit deletes go
//   with their rows or columns. An insertion that pushes a cell past the last row or column is
//   refused (`grid-full`); a row with no cells there is cut, as a column entry is (design D4).
// - Formulas: each `x:f` text moves its references (`references.ts`). Array formula ranges move
//   as a whole; an insertion that splits one, or a deletion that removes part of one, is refused.
//   A data table formula on the edited sheet is refused: its `@r1` and `@r2` inputs are
//   references that this change does not move.
// - Shared formulas: a child's formula is its master's text moved by the child's offset. When
//   the edit moves the master's references and a child's references differently, or deletes
//   the master, the child is written as its own formula (unshared). A master with no shared
//   child left becomes a normal formula. The master's `@ref` moves as a span. The store never
//   writes a new shared formula, and a master that stays shared never gains a sheet-qualified
//   reference (`gainsSheetPrefix`): a shared formula with one fails to open in the save
//   check (`scripts/fixtures/structure-case.ts`).
// - Formulas inside `mc:AlternateContent` in a cell (`wrapped-formulas.ts`): the edit is refused
//   when it changes the text of a wrapped copy, and when it changes the formula of any member of
//   a shared formula with a wrapped member, as each master copy gives it. On the edited sheet, it
//   is also refused when it moves, resizes, or deletes the range of a wrapped array or shared
//   formula master, when a wrapped data table formula is on the sheet, and when it moves or
//   deletes a cell of a shared formula that has a wrapped member. A cell whose wrapped formulas
//   the edit leaves as they are moves as it is, and a cell that the edit deletes goes with them.
// - A shared formula group is keyed by the number of `@si` (`sharedIndexKey`, 18.3.1.40:
//   `unsignedInt`), so `0` and `00` are one group. A shared formula whose `@si` does not read is
//   refused, as its group is not known.
// - An `x:f` that holds an element (Markup Compatibility content inside `ST_Formula`, 18.18.35;
//   ECMA-376 Part 3, 7.3 and 7.5): the edit keeps it as it is, and is refused when it would
//   change any text that a reader can take from it (`carrier-text.ts`), or would rewrite it as
//   a shared formula master or child.

import type { Element, Node, XmlPart } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { formatCellRef, parseCellRef } from '../cell-ref.ts';
import { sheetIndex, type CellEntry } from '../workbook/sheet-index.ts';
import { tokenizeFormula, type FormulaToken } from '../formula/tokenizer.ts';
import { formatTokens, moveFormula, normalizeFormula } from '../formula/format.ts';
import { IdSource, textNode, withAttr } from '../store/tree-edit.ts';
import type { OpRejection, StructureSubject } from '../store/ops.ts';
import { cutsPart, movePosition, moveSpan, pushedOut, splits } from './axis.ts';
import { moveReferences, moveTokens, type MovedText, type ReferenceContext } from './references.ts';
// Read x:f as ST_Formula (ECMA-376 Part 1, 18.18.35) and encode the
// moved text once on output (ST_Xstring, 22.9.2.19).
import { decodeXstring, encodeXstring } from '../workbook/xstring.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import { formulaHoldsElement, sharedIndexKey } from '../workbook/shared-index.ts';
import { carrierReadings } from '../table-edit/carrier-text.ts';
import { wrappedTextProblem, type WrappedProblem } from './wrapped-formulas.ts';
import { countMoveWork } from './move-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`move-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** A move of the references in formula text. */
type MoveText = (text: string) => MovedText;

/**
 * A refusal of a structural edit that names what holds the reference: as the file names it in
 * `subject` and `detail`, and as a kind and display name in `about`, for user text.
 */
export const blocked = (subject: string, detail: string, about: StructureSubject): OpRejection => ({
  code: 'structure-blocked',
  subject,
  detail: `${subject}: ${detail}`,
  about,
});

/** A refusal that a cell holds, such as the formula of `Data!B5`. */
const cellBlocked = (ref: string, detail: string): OpRejection =>
  blocked(ref, detail, { kind: 'cell', name: ref });

/**
 * The refusal of formula text that cannot move: the code of the filter record that the text would
 * lose or leave out (`record-watch.ts`), else `structure-blocked`.
 */
export const textBlocked = (
  subject: string,
  why: WrappedProblem,
  about: StructureSubject = { kind: 'cell', name: subject }
): OpRejection => ({
  ...blocked(subject, why.reason, about),
  ...(why.record && { code: why.record }),
  ...(why.cause && { causeCell: why.cause }),
});

/** A refusal for the text of a formula that a cell keeps inside `mc:AlternateContent`. */
const wrappedTextBlocked = (ref: string, problem: WrappedProblem): OpRejection =>
  problem.record ? textBlocked(ref, problem) : wrappedBlocked(ref, problem.reason);

/** A refusal for a formula that a cell keeps inside `mc:AlternateContent`. */
const wrappedBlocked = (ref: string, detail: string): OpRejection =>
  blocked(ref, detail, { kind: 'wrapped-formula', name: ref });

/** A refusal of an insertion that would push content out of the grid, named as `blocked` is. */
export const gridFull = (subject: string, about: StructureSubject): OpRejection => ({
  code: 'grid-full',
  subject,
  about,
  detail: `${subject} would move past the last row or column of the sheet`,
});

/** A range of cells, 0-based and inclusive. */
export interface CellBox {
  readonly r0: number;
  readonly c0: number;
  readonly r1: number;
  readonly c1: number;
}

/** `A1` or `A1:B2` as a box, or undefined. */
export function parseBox(ref: string): CellBox | undefined {
  const colon = ref.indexOf(':');
  const a = parseCellRef(colon < 0 ? ref : ref.slice(0, colon));
  const b = colon < 0 ? a : parseCellRef(ref.slice(colon + 1));
  if (!a || !b) return undefined;
  return {
    r0: Math.min(a.row, b.row),
    c0: Math.min(a.col, b.col),
    r1: Math.max(a.row, b.row),
    c1: Math.max(a.col, b.col),
  };
}

/** The text of a box: one cell, or a range. */
export function boxRef(b: CellBox): string {
  const from = formatCellRef({ row: b.r0, col: b.c0 });
  return b.r0 === b.r1 && b.c0 === b.c1
    ? from
    : `${from}:${formatCellRef({ row: b.r1, col: b.c1 })}`;
}

/** The box moved along the edit's axis, or null when nothing of it is left. */
export function moveBox(ctx: ReferenceContext, b: CellBox): CellBox | null {
  const rows = ctx.edit.axis === 'rows';
  const span = moveSpan(ctx.edit, rows ? b.r0 : b.c0, rows ? b.r1 : b.c1);
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countMoveWork(
      span && span[0] === (rows ? b.r0 : b.c0) && span[1] === (rows ? b.r1 : b.c1)
        ? 'untouchedReferences'
        : 'movedReferences'
    );
  if (!span) return null;
  return rows ? { ...b, r0: span[0], r1: span[1] } : { ...b, c0: span[0], c1: span[1] };
}

/** The span of a box along the edit's axis. */
export const axisSpan = (ctx: ReferenceContext, b: CellBox): readonly [number, number] =>
  ctx.edit.axis === 'rows' ? [b.r0, b.r1] : [b.c0, b.c1];

/** A formula element with new text, and with attributes removed. */
function rewriteFormula(
  ids: IdSource,
  f: Element,
  text: string | undefined,
  drop: readonly string[] = [],
  set: readonly (readonly [string, string])[] = []
): Element {
  let out: Element = {
    ...f,
    attrs: f.attrs.filter((a) => !(a.ns === '' && drop.includes(a.local))),
  };
  for (const [name, value] of set) out = withAttr(out, name, value);
  if (text !== undefined) out = { ...out, children: [textNode(ids, encodeXstring(text))] };
  return out;
}

/**
 * Why the edit cannot keep an `x:f` that holds an element as it is: a text that a reader can take
 * from it (`carrierReadings`) whose references the edit moves or cannot read, or more readings
 * than the limit. Undefined when every reading stays as it is.
 */
function heldTextProblem(f: Element, ctx: ReferenceContext): WrappedProblem | undefined {
  const readings = carrierReadings(f);
  if (!readings)
    return {
      reason: 'a formula holds markup compatibility content with more readings than the edit reads',
    };
  for (const stored of readings) {
    const text = decodeXstring(stored);
    if (text === '') continue;
    const m = moveReferences(text, ctx);
    if (!m.ok && m.record)
      return { reason: m.reason, record: m.record, ...(m.cause && { cause: m.cause }) };
    if (!m.ok || m.changed)
      return {
        reason: 'the edit changes a formula whose text is inside markup compatibility content',
      };
  }
  return undefined;
}

/** The context of the text of one cell: the checks of a new record read its position. */
const inCell = (ctx: ReferenceContext, cell: CellEntry): ReferenceContext =>
  ctx.watch ? { ...ctx, cell } : ctx;

/** The worksheet part after the edit, or the refusal. `target` is the edited sheet. */
export function moveSheetCells(
  part: XmlPart,
  name: string,
  ctx: ReferenceContext,
  target: boolean
): XmlPart | OpRejection {
  const index = sheetIndex(part);
  const sheetData = index.sheetData;
  if (!sheetData) return part;
  const e = ctx.edit;
  const rows = e.axis === 'rows';
  const ids = new IdSource(part);
  const at = (entry: { row: number; col: number }) => `${name}!${formatCellRef(entry)}`;
  /** The new position of a cell, or null when the edit deletes it or pushes it out. */
  const moved = (row: number, col: number): { row: number; col: number } | null => {
    if (!target) return { row, col };
    const q = movePosition(e, rows ? row : col);
    return q === null ? null : rows ? { row: q, col } : { row, col: q };
  };
  // A formula that the edit deletes goes with its record, so it loses no reference.
  const deleted: ReferenceContext = { ...ctx, record: undefined };
  // New `x:f` elements by the cell element that holds them.
  const formulas = new Map<Element, Element>();
  const masters = new Map<string, CellEntry>();
  const shared = new Map<string, CellEntry[]>();
  const wrapped: CellEntry[] = [];
  // The cells in document order, with no copy of the keys (`SheetIndex.cells`).
  for (const entry of index.cells.values()) {
    if (wrappedFormulas(entry.el).length > 0) wrapped.push(entry);
    const f = child(entry.el, 'x:f');
    if (!f) continue;
    const t = attr(f, 't');
    const si = attr(f, 'si');
    if (t === 'dataTable') {
      if (target) return cellBlocked(at(entry), 'a data table formula refers to input cells');
      continue;
    }
    if (t === 'shared' && si !== undefined) {
      const key = sharedIndexKey(si);
      if (key === undefined)
        return cellBlocked(at(entry), 'the group index of a shared formula cannot be read');
      if (attr(f, 'ref') !== undefined) {
        if (masters.has(key)) return cellBlocked(at(entry), `two masters of shared formula ${key}`);
        masters.set(key, entry);
      } else {
        let list = shared.get(key);
        if (!list) shared.set(key, (list = []));
        list.push(entry);
      }
      continue;
    }
    const held = formulaHoldsElement(f);
    if (held) {
      const problem = heldTextProblem(f, inCell(ctx, entry));
      if (problem) return textBlocked(at(entry), problem);
    }
    const text = held ? '' : decodeXstring(textOf(f));
    let ref: string | undefined;
    const fRef = attr(f, 'ref');
    if (t === 'array' && fRef !== undefined && target) {
      const box = parseBox(fRef);
      if (!box) return cellBlocked(at(entry), `the array formula range ${fRef} cannot be read`);
      const [a, b] = axisSpan(ctx, box);
      if (splits(e, a, b) || cutsPart(e, a, b))
        return cellBlocked(`${name}!${fRef}`, 'the edit splits an array formula range');
      if (pushedOut(e, b))
        return gridFull(`${name}!${fRef}`, { kind: 'cell', name: `${name}!${fRef}` });
      const next = moveBox(ctx, box);
      if (next && boxRef(next) !== fRef) ref = boxRef(next);
    }
    if (text === '' && ref === undefined) continue;
    const own = ctx.record && moved(entry.row, entry.col) === null ? deleted : inCell(ctx, entry);
    const m = text === '' ? { ok: true as const, text, changed: false } : moveReferences(text, own);
    if (!m.ok) return textBlocked(at(entry), m);
    if (m.changed || ref !== undefined)
      formulas.set(
        entry.el,
        rewriteFormula(ids, f, m.changed ? m.text : undefined, [], ref ? [['ref', ref]] : [])
      );
  }
  const w = wrappedBlocker(ctx, name, wrapped, masters, shared, moved, target);
  if (w) return w;
  for (const [si, master] of masters) {
    const r = moveShared(ids, ctx, name, master, shared.get(si) ?? [], moved, target);
    if ('code' in r) return r;
    for (const [cell, f] of r) formulas.set(cell, f);
  }
  // A range that ends next to a new record can be right only beside its neighbors, so the last
  // check of a new record waits until every formula of the sheet is read.
  const late = ctx.watch?.finish();
  // No formula is at fault here, so the refusal names the filter. Its sheet can be another one.
  if (late === 'links') {
    const why =
      'the links between the formulas of the records take more steps than the store checks';
    const { sheet } = ctx.watch!;
    return {
      ...blocked(sheet, why, { kind: 'filter', name: sheet }),
      causeUnreadable: true,
    };
  }
  if (late) {
    const name = at(late.host);
    const why = { reason: late.problem.reason, record: late.problem.code };
    return textBlocked(name, why, { kind: late.unclear ? 'unclear-balance' : 'cell', name });
  }
  if (!target && formulas.size === 0) return part;
  return rewriteRows(part, ids, sheetData, formulas, ctx, target, name);
}

/**
 * Why the edit is refused for a formula that a cell keeps inside `mc:AlternateContent`, or
 * undefined (`wrapped-formulas.ts`). `wrapped` lists the cells with such a formula; `masters`
 * and `shared` are the direct shared formula cells by `@si`.
 */
function wrappedBlocker(
  ctx: ReferenceContext,
  name: string,
  wrapped: readonly CellEntry[],
  masters: ReadonlyMap<string, CellEntry>,
  shared: ReadonlyMap<string, readonly CellEntry[]>,
  moved: (row: number, col: number) => { row: number; col: number } | null,
  target: boolean
): OpRejection | undefined {
  const at = (entry: CellEntry) => `${name}!${formatCellRef(entry)}`;
  const stays = (entry: CellEntry): boolean => {
    const to = moved(entry.row, entry.col);
    return to !== null && to.row === entry.row && to.col === entry.col;
  };
  const moveIn =
    (entry: CellEntry): MoveText =>
    (text) =>
      moveReferences(text, inCell(ctx, entry));
  // The cells of each shared formula with a wrapped member, and its wrapped master copies, by
  // `@si`. The loop reads each wrapped formula one time, so a cell with copies in many groups
  // costs no more than its copies.
  const groups = new Map<string, CellEntry[]>();
  const copies = new Map<string, MasterCopy[]>();
  for (const entry of wrapped) {
    // A cell that the edit deletes takes its formula with it: only its range and its shared
    // formula, which other cells read, are checked.
    const gone = target && moved(entry.row, entry.col) === null;
    for (const f of wrappedFormulas(entry.el)) {
      const t = attr(f, 't');
      const si = attr(f, 'si');
      const fRef = attr(f, 'ref');
      if (t === 'dataTable' && target)
        return wrappedBlocked(
          at(entry),
          'a data table formula inside mc:AlternateContent refers to input cells'
        );
      if (formulaHoldsElement(f))
        return wrappedBlocked(
          at(entry),
          'a formula inside mc:AlternateContent holds markup compatibility content in its text'
        );
      if (t === 'shared' && si !== undefined) {
        const key = sharedIndexKey(si);
        if (key === undefined)
          return wrappedBlocked(
            at(entry),
            'the group index of a shared formula inside mc:AlternateContent cannot be read'
          );
        let list = groups.get(key);
        if (!list) groups.set(key, (list = []));
        // The cells come in order, so a cell with two such copies is the last one listed.
        if (list[list.length - 1] !== entry) list.push(entry);
        if (fRef !== undefined) {
          let own = copies.get(key);
          if (!own) copies.set(key, (own = []));
          own.push({ entry, text: decodeXstring(textOf(f)) });
        }
      }
      // An array or shared formula master: its range keeps its text only when it stays.
      if ((t === 'array' || t === 'shared') && fRef !== undefined && target) {
        const box = parseBox(fRef);
        const next = box ? moveBox(ctx, box) : null;
        if (!box || !next || boxRef(next) !== boxRef(box) || !stays(entry))
          return wrappedBlocked(
            at(entry),
            `the edit changes the range ${fRef} of a formula inside mc:AlternateContent`
          );
      }
      const problem = gone
        ? undefined
        : wrappedTextProblem(decodeXstring(textOf(f)), moveIn(entry));
      if (problem) return wrappedTextBlocked(at(entry), problem);
    }
  }
  for (const [si, list] of groups) {
    const master = masters.get(si);
    const direct = shared.get(si) ?? [];
    const moves = !list.every(stays) || (master && !stays(master)) || !direct.every(stays);
    if (target && moves)
      return wrappedBlocked(
        at(list[0]!),
        `the edit moves a cell of shared formula ${si}, which has a member inside mc:AlternateContent`
      );
    const problem = sharedGroupProblem(si, master, direct, list, copies.get(si) ?? [], moveIn);
    if (problem) return wrappedTextBlocked(at(problem.entry), problem);
  }
  return undefined;
}

/** The most distinct master texts that one shared formula can have in its master cell. */
const MAX_MASTER_TEXTS = 4;

/** A wrapped master copy of a shared formula: the cell and the formula text. */
interface MasterCopy {
  readonly entry: CellEntry;
  readonly text: string;
}

/**
 * Why the edit cannot keep a shared formula with a member inside `mc:AlternateContent`, and the
 * cell that the reason is about, or undefined. Each member's formula is the master text moved by
 * the member's offset. The direct master and each wrapped master copy give the text, so every
 * member is checked against every distinct copy (`copies` lists the wrapped ones, in cell
 * order). A member whose text the edit would change, or
 * cannot read, refuses the edit: the store would write that member as its own formula, and it
 * does not rewrite a wrapped copy. A group with no master is left as it is, as a direct one is.
 * Master copies in two cells are refused, as two direct masters are. More than
 * `MAX_MASTER_TEXTS` distinct texts are refused too, so one group costs a fixed number of
 * passes over its members. `wrappedBlocker` reads each wrapped copy one time, and each cell is
 * a member of a group for each `@si` that it holds, so all groups together cost a fixed number
 * of passes over the formulas of the sheet, whatever the file holds.
 */
function sharedGroupProblem(
  si: string,
  master: CellEntry | undefined,
  direct: readonly CellEntry[],
  wrapped: readonly CellEntry[],
  copies: readonly MasterCopy[],
  moveIn: (entry: CellEntry) => MoveText
): (WrappedProblem & { readonly entry: CellEntry }) | undefined {
  let origin = master;
  const texts = new Set<string>();
  if (master) texts.add(decodeXstring(textOf(child(master.el, 'x:f')!)));
  for (const { entry, text } of copies) {
    if (origin && origin !== entry) return { entry, reason: `two masters of shared formula ${si}` };
    origin = entry;
    texts.add(text);
    if (texts.size > MAX_MASTER_TEXTS)
      return {
        entry,
        reason: `shared formula ${si} has more master copies than the editor reads`,
      };
  }
  if (!origin) return undefined;
  // The wrapped members come first, so the refusal names one when it can.
  const members = new Set<CellEntry>(wrapped);
  if (master) members.add(master);
  for (const entry of direct) members.add(entry);
  const group = `shared formula ${si}, which has a member inside mc:AlternateContent`;
  for (const text of texts) {
    const read = tokenizeFormula(text);
    if (!read.ok)
      return { entry: origin, reason: `the master of ${group} cannot be read (${read.problem})` };
    for (const entry of members) {
      const own = formatTokens(read.tokens, {
        rows: entry.row - origin.row,
        cols: entry.col - origin.col,
      });
      if (!own.ok) return { entry, reason: `the formula of ${group} moves out of the grid` };
      const r = moveIn(entry)(own.text);
      if (!r.ok)
        return {
          entry,
          reason: `the formula of ${group} (${r.reason})`,
          ...(r.record && { record: r.record }),
          ...(r.cause && { cause: r.cause }),
        };
      if (r.changed) return { entry, reason: `the edit changes the formula of ${group}` };
    }
  }
  return undefined;
}

/** The number of sheet-qualified references and names in a token list. */
function qualifiedCount(tokens: readonly FormulaToken[]): number {
  let n = 0;
  for (const t of tokens) if ('sheet' in t && t.sheet) n += 1;
  return n;
}

/**
 * Whether formula text `after` holds more sheet-qualified references than `before`, or cannot be
 * read. A moved reference keeps its prefix as written, so a move never adds one; this check
 * keeps that true for every shared formula that the store writes.
 */
export function gainsSheetPrefix(before: string, after: string): boolean {
  const a = tokenizeFormula(before);
  const b = tokenizeFormula(after);
  if (!a.ok || !b.ok) return true;
  return qualifiedCount(b.tokens) > qualifiedCount(a.tokens);
}

/** The new `x:f` elements of one shared formula group, or the refusal. */
function moveShared(
  ids: IdSource,
  ctx: ReferenceContext,
  name: string,
  master: CellEntry,
  children: readonly CellEntry[],
  moved: (row: number, col: number) => { row: number; col: number } | null,
  target: boolean
): Map<Element, Element> | OpRejection {
  const out = new Map<Element, Element>();
  const at = (entry: CellEntry) => `${name}!${formatCellRef(entry)}`;
  const f = child(master.el, 'x:f')!;
  if (formulaHoldsElement(f))
    return cellBlocked(
      at(master),
      'the shared formula text is inside markup compatibility content, so it is not one formula'
    );
  const text = decodeXstring(textOf(f));
  const read = tokenizeFormula(text);
  if (!read.ok)
    return cellBlocked(at(master), `the shared formula text cannot be read (${read.problem})`);
  const masterTo = moved(master.row, master.col);
  // A deleted master goes with its record: only its text is moved, for the children.
  const own = masterTo ? inCell(ctx, master) : { ...ctx, record: undefined };
  const m = moveTokens(text, read.tokens, own);
  if (!m.ok) return textBlocked(at(master), m);
  const masterNorm = normalizeFormula(m.text);
  if (!masterNorm.ok) return cellBlocked(at(master), 'the moved shared formula cannot be read');
  let kept = 0;
  for (const entry of children) {
    const to = moved(entry.row, entry.col);
    if (!to) continue;
    const own = formatTokens(read.tokens, {
      rows: entry.row - master.row,
      cols: entry.col - master.col,
    });
    if (!own.ok) return cellBlocked(at(entry), 'the shared formula moves out of the grid');
    const ownMoved = moveReferences(own.text, inCell(ctx, entry));
    if (!ownMoved.ok) return textBlocked(at(entry), ownMoved);
    if (masterTo) {
      const derived = moveFormula(masterNorm.text, {
        rows: to.row - masterTo.row,
        cols: to.col - masterTo.col,
      });
      const ownNorm = normalizeFormula(ownMoved.text);
      if (derived.ok && ownNorm.ok && derived.text === ownNorm.text) {
        kept += 1;
        continue;
      }
    }
    const cf = child(entry.el, 'x:f')!;
    if (formulaHoldsElement(cf))
      return cellBlocked(
        at(entry),
        'the shared formula child holds markup compatibility content that a rewrite would drop'
      );
    out.set(entry.el, rewriteFormula(ids, cf, ownMoved.text, ['t', 'si', 'ref']));
  }
  if (!masterTo) return out;
  const ref = attr(f, 'ref')!;
  let newRef: string | undefined;
  // A master that had children and keeps none becomes a normal formula.
  const lone = kept === 0 && children.length > 0;
  if (target && !lone) {
    const box = parseBox(ref);
    const next = box ? moveBox(ctx, box) : null;
    if (!next) return cellBlocked(at(master), `the shared formula range ${ref} cannot be moved`);
    if (boxRef(next) !== ref) newRef = boxRef(next);
  }
  if (!lone && m.changed && gainsSheetPrefix(text, m.text))
    return cellBlocked(
      at(master),
      'the moved shared formula would gain a sheet-qualified reference'
    );
  if (lone) out.set(master.el, rewriteFormula(ids, f, m.text, ['t', 'si', 'ref']));
  else if (m.changed || newRef)
    out.set(
      master.el,
      rewriteFormula(ids, f, m.changed ? m.text : undefined, [], newRef ? [['ref', newRef]] : [])
    );
  return out;
}

/** The part with its rows and cells moved and its formulas replaced. */
function rewriteRows(
  part: XmlPart,
  ids: IdSource,
  sheetData: Element,
  formulas: ReadonlyMap<Element, Element>,
  ctx: ReferenceContext,
  target: boolean,
  name: string
): XmlPart | OpRejection {
  const index = sheetIndex(part);
  const e = ctx.edit;
  const rows = e.axis === 'rows';
  const rowOf = new Map<Element, number>();
  for (const [r, el] of index.rows) rowOf.set(el, r);
  const cellOf = new Map<Element, CellEntry>();
  for (const entry of index.cells.values()) cellOf.set(entry.el, entry);
  const out: Node[] = [];
  let changed = false;
  for (const node of sheetData.children) {
    const r = node.type === 'element' ? rowOf.get(node) : undefined;
    if (node.type !== 'element' || r === undefined) {
      out.push(node);
      continue;
    }
    const band = `${name}!${r + 1}:${r + 1}`;
    const hasCells = node.children.some((n) => n.type === 'element' && n.kind === 'cell');
    let nr = r;
    if (target && rows) {
      const q = movePosition(e, r);
      if (q === null) {
        // Deleted, or pushed past the last row: a row with cells refuses, a row with only
        // properties is cut, as a column entry is (design D4).
        if (e.kind === 'insert' && hasCells) return gridFull(band, { kind: 'row', name: band });
        changed = true;
        continue;
      }
      nr = q;
    }
    const kids: Node[] = [];
    let rowChanged = nr !== r;
    for (const c of node.children) {
      const entry = c.type === 'element' ? cellOf.get(c) : undefined;
      if (c.type !== 'element' || !entry) {
        if (target && c.type === 'element')
          return blocked(band, 'the row holds content that is not a cell', {
            kind: 'row',
            name: band,
          });
        kids.push(c);
        continue;
      }
      const ref = `${name}!${formatCellRef(entry)}`;
      // A formula is named as a formula (`cell`); any other content as the cell's content.
      const content: StructureSubject = {
        kind: c.children.some((n) => n.type === 'element' && n.local === 'f')
          ? 'cell'
          : 'cell-content',
        name: ref,
      };
      if (target && c.children.some((n) => n.type === 'element' && n.local === 'extLst'))
        return blocked(ref, 'the cell holds extension content', content);
      let nc = entry.col;
      if (target && !rows) {
        const q = movePosition(e, entry.col);
        if (q === null) {
          if (e.kind === 'insert') return gridFull(ref, content);
          rowChanged = true;
          continue;
        }
        nc = q;
      }
      const f = formulas.get(c);
      if (nr === r && nc === entry.col && !f) {
        kids.push(c);
        continue;
      }
      let cell: Element = withAttr(c, 'r', formatCellRef({ row: nr, col: nc }));
      if (f)
        cell = {
          ...cell,
          children: cell.children.map((n) => (n.type === 'element' && n.local === 'f' ? f : n)),
        };
      kids.push(cell);
      rowChanged = true;
    }
    if (!rowChanged) {
      out.push(node);
      continue;
    }
    changed = true;
    // Every cell of a changed row gets an explicit reference (the part checks read it).
    const withRefs = kids.map((k) => {
      const entry = k.type === 'element' ? cellOf.get(k) : undefined;
      return entry && attr(entry.el, 'r') === undefined
        ? withAttr(entry.el, 'r', formatCellRef({ row: nr, col: entry.col }))
        : k;
    });
    let row: Element = withAttr({ ...node, children: withRefs }, 'r', String(nr + 1));
    // `spans` is a hint that a column edit makes wrong; dropping it is always valid.
    if (target && !rows) row = withAttr(row, 'spans', undefined);
    out.push(row);
  }
  if (!changed) return part;
  const root = {
    ...part.root,
    children: part.root.children.map((n) =>
      n === sheetData ? { ...sheetData, children: out } : n
    ),
  };
  return { partName: part.partName, root, nextId: ids.next };
}
