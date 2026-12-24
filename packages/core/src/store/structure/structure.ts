// The structural ops of design D4: insert and delete rows and columns of one worksheet.
//
// One op moves every reference that design D4 lists, in every part, or refuses the whole edit
// with a typed reason that names the element, the part, or the cell; it never writes a partly
// moved workbook. The order is: check the arguments and the blockers (`blockers.ts`), then move
// the cells and formulas of every sheet (`sheet-cells.ts`), the elements of every sheet
// (`sheet-elements.ts`), the drawing anchors of the edited sheet (`drawing.ts`), and the
// defined names of the workbook. A formula or a defined name inside `mc:AlternateContent` that
// the edit would change refuses it (`wrapped-formulas.ts`). A hyperlink relationship target that
// is a fragment (`#Sheet1!A1`) moves as a hyperlink location does, and a hyperlink that a
// deletion removes takes its relationship with it (`hyperlink-rels.ts`). A row edit inside the
// range of the sheet filter adds or deletes one record (`filter-records.ts`).
//
// Undo: a structural edit rewrites references across the workbook, so its inverse puts back
// each part that it changed (`restoreParts`), as the inverse of a format edit puts back the
// styles part (`restoreStyles`). The redo entry is the inverse of that. The side effects of
// designs D3 and D5 (the stale flag and the dropped calculation chain) are not in the inverse:
// `applyOps` adds them again, so undo never brings the stale chain back or clears the flag.

import { asciiFold } from '@eigenpal/ooxml-core';
import type { Node, XmlPart } from '../package/tree.ts';
import { attr, textOf } from '../package/query.ts';
import { xmlPartOf, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { sheetNameKey, sheetsByKey, workbookIndex } from '../workbook/workbook-index.ts';
import { withFullCalcOnLoad, workbookHasFormula } from '../store/calc.ts';
import { sheetTarget } from '../store/cells.ts';
import { IdSource, textNode } from '../store/tree-edit.ts';
import {
  refuse,
  type OpRejection,
  type OpResult,
  type StructuralOpName,
  type WorkbookOp,
} from '../store/ops.ts';
import { axisLimit, type AxisEdit } from './axis.ts';
import { linksOf, moveReferences, readsOf, type ReferenceContext } from './references.ts';
import { moveSheetCells, textBlocked } from './sheet-cells.ts';
import { moveSheetElements } from './sheet-elements.ts';
import { drawingBlocker, moveDrawing } from './drawing.ts';
import { moveHyperlinkTargets, withoutDeletedHyperlinks } from './hyperlink-rels.ts';
import { longSheetNameBlocker, sheetMentions, workbookBlocker } from './blockers.ts';
import {
  ownRowRead,
  rangeEnds,
  RecordCells,
  recordReads,
  type RecordScope,
} from './record-cells.ts';
import { amountUses } from './amount-uses.ts';
import { DeletedTotals } from './record-lost.ts';
import { keysDiffer, typedKey } from './typed-keys.ts';
import { RecordWatch } from './record-watch.ts';
import {
  filterColumnBlocker,
  filterRecordEdit,
  withNewRecord,
  type RecordEdit,
} from './filter-records.ts';
import { sheetVerdict, type CheckNeedles } from './sheet-verdicts.ts';
import { linkedScans } from './drawing-links.ts';
import { cellKey, sheetIndex, type CellEntry } from '../workbook/sheet-index.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { sharedFormulaText } from '../store/shared-formulas.ts';
import { isAlternateContent, wrappedDefinedNames, wrappedTextProblem } from './wrapped-formulas.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The structural ops. */
export type StructuralOp = Extract<WorkbookOp, { readonly op: StructuralOpName }>;

/** One part to put back: an earlier revision of it, or `null` to remove it. */
export interface PartRestore {
  readonly partName: string;
  readonly part: PackagePart | null;
}

const isRefusal = (r: unknown): r is OpRejection =>
  typeof r === 'object' && r !== null && 'code' in r;

/** The axis edit of an op, or the refusal of its arguments. */
function axisEditOf(op: StructuralOp): AxisEdit | OpRejection {
  const axis = op.op === 'insertRows' || op.op === 'deleteRows' ? 'rows' : 'cols';
  const kind = op.op === 'insertRows' || op.op === 'insertColumns' ? 'insert' : 'delete';
  const limit = axisLimit(axis);
  const { start, count } = op;
  const fits =
    Number.isInteger(start) &&
    Number.isInteger(count) &&
    start >= 1 &&
    start <= limit &&
    count >= 1 &&
    count <= limit &&
    (kind === 'insert' || start + count - 1 <= limit);
  if (!fits)
    return {
      code: 'bad-reference',
      detail: `${op.op} ${start} count ${count} is outside the ${axis} of the grid`,
    };
  return { axis, kind, at: start - 1, count };
}

/** The start of each built-in name (`CT_DefinedName`, 18.2.5), with folded case. */
const BUILT_IN = asciiFold('_xlnm.');
/** The built-in name of the filtered range. */
const FILTER_NAME = asciiFold('_xlnm._FilterDatabase');

/** The workbook part with the references of its defined names moved, or the refusal. */
function moveDefinedNames(
  part: XmlPart,
  ctx: Omit<ReferenceContext, 'host'>
): XmlPart | OpRejection {
  const ids = new IdSource(part);
  const children: Node[] = [];
  let changed = false;
  // A defined name has no host sheet: a reference without a sheet is not certain.
  const named: ReferenceContext = { ...ctx, host: undefined };
  const move = (text: string) => moveReferences(text, named);
  // A built-in name, such as a print area, takes no amount.
  const builtIn: ReferenceContext = {
    ...named,
    record: ctx.record && { ...ctx.record, lostBy: undefined },
  };
  /** The refusal for a defined name in the branches of a wrapper, or undefined. */
  const wrappedRefusal = (wrapper: Node): OpRejection | undefined => {
    if (!isAlternateContent(wrapper)) return undefined;
    for (const name of wrappedDefinedNames(wrapper)) {
      const problem = wrappedTextProblem(textOf(name), move, 'a defined name');
      if (problem)
        return textBlocked(`x:definedName ${attr(name, 'name') ?? ''}`, problem, {
          kind: 'defined-name',
          name: attr(name, 'name') ?? '',
        });
    }
    return undefined;
  };
  for (const node of part.root.children) {
    if (node.type !== 'element' || node.kind !== 'definedNames') {
      // A defined name list inside a wrapper of the workbook element.
      const inside = wrappedRefusal(node);
      if (inside) return inside;
      children.push(node);
      continue;
    }
    const names: Node[] = [];
    for (const el of node.children) {
      const inside = wrappedRefusal(el);
      if (inside) return inside;
      const text = el.type === 'element' && el.kind === 'definedName' ? textOf(el) : '';
      if (el.type !== 'element' || text === '') {
        names.push(el);
        continue;
      }
      // The built-in name of the filtered range (18.2.5) is no total: it moves with its cells, also
      // when it holds the range of an earlier filter. The user does not see it to correct it.
      const name = asciiFold(attr(el, 'name') ?? '');
      const m = !name.startsWith(BUILT_IN)
        ? move(text)
        : moveReferences(text, name === FILTER_NAME ? { ...builtIn, watch: undefined } : builtIn);
      if (!m.ok)
        return textBlocked(`x:definedName ${attr(el, 'name') ?? ''}`, m, {
          kind: 'defined-name',
          name: attr(el, 'name') ?? '',
        });
      names.push(m.changed ? { ...el, children: [textNode(ids, m.text)] } : el);
      changed ||= m.changed;
    }
    children.push({ ...node, children: names });
  }
  if (!changed) return part;
  return { partName: part.partName, root: { ...part.root, children }, nextId: ids.next };
}

/**
 * Why every structural edit of the worksheet `sheet` is refused, whatever rows or columns it
 * names, or undefined: the sheet is not a worksheet, a sheet has cells that the editor cannot
 * read, or a blocker holds a reference that the edit would move (`blockers.ts`).
 * The blockers do not depend on the edited rows or columns, so the editor reads this as the
 * state of its structural commands. An edit that passes can still be refused by its own rows
 * or columns, for example with `grid-full`. The drawing of the edited sheet refuses every edit
 * when it cannot be read or relates to a part that can refer to cells (`drawingBlocker`). A
 * hyperlink target that the edit moves can also
 * refuse it (`moveHyperlinkTargets`): a fragment target with a `%` escape, or a hyperlink with
 * both `@r:id` and `@location`, refuses only an edit that changes the place it names, so it
 * depends on the rows or columns and is not part of this check. `applyStructure` runs the same
 * check first. A sheet filter refuses only the column edits ({@link columnStructureBlocker}), and a
 * row edit by its rows (`filter-records.ts`).
 */
export function structureBlocker(pkg: XlsxPackage, sheet: string): OpRejection | undefined {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('structureChecks');
  const target = sheetTarget(pkg, sheet);
  if ('code' in target) return target;
  const index = target.index;
  const entry = index.sheets.find((s) => s.partName === target.part.partName)!;
  // Another sheet with the same name without case, which only a file can hold: a prefix such
  // as `DATA!A1` can name either sheet, so no reference can move with certainty.
  const twin = sheetsByKey(index, entry.name).find((s) => s !== entry);
  if (twin)
    return {
      code: 'sheet-name-ambiguous',
      subject: twin.name,
      detail: `the sheets ${JSON.stringify(entry.name)} and ${JSON.stringify(twin.name)} have the same name without case`,
    };
  const long = longSheetNameBlocker(index);
  if (long) return long;
  const names = index.sheets.map((s) => s.name);
  const needles = sheetMentions(entry.name, names);
  const wb = workbookBlocker(pkg, index, needles);
  if (wb) return wb;
  // Each worksheet in tab order: its first sheet index problem, then its blocker. A sheet whose
  // inputs did not change since an earlier check reuses that verdict (`sheet-verdicts.ts`). The
  // scans of the parts that drawings link to are kept for this check (`drawing-links.ts`).
  const check: CheckNeedles = {
    needles,
    key: JSON.stringify([entry.name, names]),
    scanned: linkedScans(),
    checked: new Map(),
  };
  for (const other of index.sheets) {
    const part = other.kind === 'worksheet' ? xmlPartOf(pkg, other.partName) : undefined;
    if (!part) continue;
    const isTarget = part.partName === target.part.partName;
    // The index of each worksheet is read here, once. A sheet whose verdict is reused was indexed
    // by the check that made the verdict, so this read is a hit of the index cache.
    const sheet = sheetIndex(part);
    const verdict = sheetVerdict(pkg, part, sheet, other.name, isTarget, check);
    if (verdict) return verdict;
  }
  return drawingBlocker(pkg, target.part);
}

/**
 * Why every insert and delete of columns of the worksheet `sheet` is refused when
 * {@link structureBlocker} gives no refusal, or undefined: the sheet has a filter (`x:autoFilter`,
 * `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2), whose columns the store does not move.
 */
export function columnStructureBlocker(pkg: XlsxPackage, sheet: string): OpRejection | undefined {
  const target = sheetTarget(pkg, sheet);
  return 'code' in target ? target : filterColumnBlocker(target.part, sheet);
}

/**
 * What a deleted record holds. `amounts` are the columns whose cell takes an amount of the record:
 * through single cells of the record, such as `F3=C3-D3`, or through a cumulative range, such as
 * `F3=SUM(C$1:C3)`. A cell whose neighbor record takes the next cell of another sheet holds a value
 * of its record too: `F3=Report!C3` with `F4=Report!C4`. The pass reads the formulas of that row,
 * and for a range or a link to another sheet the cell above and the cell below each one. `lostBy`
 * finds the ranges that lose amounts of other records with it (`record-lost.ts`), and reads nothing
 * before the first range.
 */
function deletedAmounts(
  pkg: XlsxPackage,
  part: XmlPart,
  { deleted = [], beside = [], list, index }: RecordEdit,
  ctx: ReferenceContext,
  sheet: string
): Pick<RecordScope, 'amounts' | 'lostBy'> {
  const { at } = ctx.edit;
  const cells = new RecordCells(at, list);
  // A wrapped formula has a copy for each kind of reader, so each copy counts.
  const textsOf = (entry: CellEntry) =>
    [undefined, ...wrappedFormulas(entry.el)].flatMap((f) => {
      const text = sharedFormulaText(part, entry, f);
      return text === undefined ? [] : [decodeXstring(text)];
    });
  const readsOfCell = (entry: CellEntry) =>
    textsOf(entry).flatMap((text) => recordReads(readsOf(text, ctx), entry.row));
  const linksOfCell = (entry: CellEntry) =>
    textsOf(entry).flatMap((text) => linksOf(text, entry.row, ctx));
  const near = new Map<number, CellEntry[]>();
  for (const entry of beside.flat()) {
    if (entry.row < list.top || entry.row > list.bottom) continue;
    near.set(entry.col, [...(near.get(entry.col) ?? []), entry]);
  }
  for (const entry of deleted) {
    const reads = readsOfCell(entry);
    const links = linksOfCell(entry);
    if (reads.length === 0 && links.length === 0) continue;
    let ends: ReadonlySet<string> | undefined;
    const nearEnds = () =>
      (ends ??= new Set(
        near.get(entry.col)?.flatMap((next) => rangeEnds(readsOfCell(next), next.row))
      ));
    const own = reads.flatMap((r) => ownRowRead(r, at, nearEnds) ?? []);
    // A value of the record from another sheet counts as a read of the record itself.
    if (links.length > 0) {
      const others = new Set(near.get(entry.col)?.flatMap(linksOfCell));
      const { left, right } = list;
      if (links.some((link) => others.has(link))) own.push({ top: at, bottom: at, left, right });
    }
    cells.add(entry, [...reads, ...own], cells.fixedValues(reads, entry));
  }
  const keyAt = (row: number, col: number) => {
    const entry = index?.cells.get(cellKey(row, col));
    return entry && typedKey(pkg, entry);
  };
  const totals =
    index &&
    new DeletedTotals({
      index,
      scope: list,
      at,
      sheet,
      usesOf: (entry) => textsOf(entry).map((text) => amountUses(text, ctx, entry)),
      fixedOf: (reads, host) => cells.fixedValues(reads, host),
      differs: (row, col) => {
        const own = keyAt(at, col);
        const other = own === undefined ? undefined : keyAt(row, col);
        return own !== undefined && other !== undefined && keysDiffer(own, other);
      },
    });
  return { amounts: cells.amountColumns(at), lostBy: totals?.lostBy };
}

/**
 * Apply one structural op. A refusal writes nothing; `applyOps` counts it for the metadata
 * movement checks (`move-work.ts`).
 */
export function applyStructure(pkg: XlsxPackage, op: StructuralOp): OpResult {
  const target = sheetTarget(pkg, op.sheet);
  if ('code' in target) return { ok: false, rejection: target };
  const edit = axisEditOf(op);
  if (isRefusal(edit)) return { ok: false, rejection: edit };
  const blocker = structureBlocker(pkg, op.sheet);
  if (blocker) return { ok: false, rejection: blocker };
  const columns = edit.axis === 'cols' ? columnStructureBlocker(pkg, op.sheet) : undefined;
  if (columns) return { ok: false, rejection: columns };
  const record = filterRecordEdit(target.part, op.sheet, edit);
  if (isRefusal(record)) return { ok: false, rejection: record };
  const index = target.index;
  const entry = index.sheets.find((s) => s.partName === target.part.partName)!;
  const order = new Map<string, number>();
  for (const s of index.sheets)
    if (!order.has(sheetNameKey(s.name))) order.set(sheetNameKey(s.name), s.index);
  const list = record?.outside ? undefined : record?.list;
  const edited = { edit, sheet: sheetNameKey(entry.name), order };
  const lost =
    list && record?.deleted
      ? deletedAmounts(pkg, target.part, record, { ...edited, host: edited.sheet }, op.sheet)
      : undefined;
  const base = { ...edited, record: list && { ...list, ...lost } };
  // The checks of a new record: one for each sheet, and one for the defined names. They share the
  // formulas of the records, so the edited sheet comes first.
  const known =
    record && edit.kind === 'insert' ? new RecordCells(edit.at, record.list) : undefined;
  const watch = (own: boolean) => known && new RecordWatch(edit.at, known, own, op.sheet);
  const visits = known ? [entry, ...index.sheets.filter((s) => s !== entry)] : index.sheets;
  // Below the last record, a refusal says that the filter leaves the row out too.
  const refusedText = (r: OpRejection): OpResult => {
    const below = record?.outside && r.code.startsWith('filter-');
    return { ok: false, rejection: below ? { ...r, belowFilter: true } : r };
  };
  const parts = new Map(pkg.parts);
  for (const sheet of visits) {
    const part = sheet.kind === 'worksheet' ? xmlPartOf(pkg, sheet.partName) : undefined;
    if (!part) continue;
    const isTarget = part.partName === target.part.partName;
    const ctx: ReferenceContext = {
      ...base,
      host: sheetNameKey(sheet.name),
      watch: watch(isTarget),
    };
    const moves = moveSheetCells(part, sheet.name, ctx, isTarget);
    if (isRefusal(moves)) return refusedText(moves);
    const cells = isTarget && record ? withNewRecord(moves, part, edit.at, record) : moves;
    // A hyperlink place is no dependent of a record, so it moves by the general rule.
    const place: ReferenceContext = { ...ctx, record: undefined, watch: undefined };
    const elements = moveSheetElements(cells, sheet.name, place, isTarget);
    if (isRefusal(elements)) return { ok: false, rejection: elements };
    const links = moveHyperlinkTargets(pkg, elements, sheet.name, (t) => moveReferences(t, place));
    if (isRefusal(links)) return { ok: false, rejection: links };
    const moved = links.part;
    if (moved !== part)
      parts.set(part.partName, { kind: 'xml', partName: part.partName, xml: moved });
    const rels = isTarget ? withoutDeletedHyperlinks(pkg, part, moved, links.rels) : links.rels;
    if (rels) parts.set(rels.partName, { kind: 'xml', partName: rels.partName, xml: rels });
    if (isTarget) {
      // The worksheets, so a drawing part that another sheet shows is not moved (12.3.8).
      const sheets = index.sheets.flatMap((s) => {
        const p = s.kind === 'worksheet' ? xmlPartOf(pkg, s.partName) : undefined;
        return p ? [[s.name, p] as const] : [];
      });
      const drawing = moveDrawing(pkg, part, edit, sheets);
      if (isRefusal(drawing)) return { ok: false, rejection: drawing };
      if (drawing && xmlPartOf(pkg, drawing.partName) !== drawing)
        parts.set(drawing.partName, { kind: 'xml', partName: drawing.partName, xml: drawing });
    }
  }
  const main = xmlPartOf(pkg, index.mainPart);
  if (main) {
    const names = moveDefinedNames(main, { ...base, watch: watch(false) });
    if (isRefusal(names)) return refusedText(names);
    if (names !== main)
      parts.set(main.partName, { kind: 'xml', partName: main.partName, xml: names });
  }
  const next: XlsxPackage = { parts };
  const restore: PartRestore[] = [];
  for (const [name, part] of next.parts) {
    const old = pkg.parts.get(name);
    if (old !== part) restore.push({ partName: name, part: old ?? null });
  }
  if (restore.length === 0) return { ok: true, pkg, inverse: [], value: false, formula: false };
  return {
    ok: true,
    pkg: next,
    inverse: [{ op: 'restoreParts', parts: restore }],
    value: true,
    formula: workbookHasFormula(next),
  };
}

/**
 * The `restoreParts` op: put back parts of an earlier revision. Its inverse is the parts it
 * replaced. It is the undo and redo of a structural edit, so it reports no value or formula
 * change: the edit that it undoes or redoes already set the stale flag of design D3 and dropped
 * the calculation chain of design D5. A restored workbook part keeps the stale flag of the
 * revision it replaces, because undo never clears that flag.
 */
export function restoreParts(pkg: XlsxPackage, list: readonly PartRestore[]): OpResult {
  const parts = new Map(pkg.parts);
  const inverse: PartRestore[] = [];
  for (const { partName, part } of list) {
    if (part !== null && part.partName !== partName)
      return refuse('bad-value', `restoreParts names ${partName} for the part ${part.partName}`);
    inverse.push({ partName, part: pkg.parts.get(partName) ?? null });
    if (part) parts.set(partName, part);
    else parts.delete(partName);
  }
  const restored: XlsxPackage = { parts };
  const index = workbookIndex(restored);
  if (!index) return refuse('unsupported-package', 'the package has no workbook part');
  const stale = workbookIndex(pkg)?.fullCalcOnLoad === true && !index.fullCalcOnLoad;
  const next = (stale ? withFullCalcOnLoad(restored) : undefined) ?? restored;
  return {
    ok: true,
    pkg: next,
    inverse: [{ op: 'restoreParts', parts: inverse }],
    value: false,
    formula: false,
  };
}
