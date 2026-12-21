// Generated workbooks, a row delta source and fact views for the derived fact tests
// (`row-facts.test.ts`). The delta source compares rows by identity, independent of
// `workbook/row-delta.ts`.
//
// The content, by ECMA-376 Part 1: rows of the cell table (`CT_Row`, 18.3.1.73, in
// `CT_SheetData`, 18.3.1.80); ordinary, shared and array formulas (`CT_CellFormula`, 18.3.1.40);
// a cell value in an element of another namespace and a formula in `mc:AlternateContent`
// (Part 3); an `x:extLst` in a row; a formula cell in an element of another namespace outside
// the cell table; and sheet protection (`CT_SheetProtection`, 18.3.1.85).

import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child } from '../package/query.ts';
import { MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import type { RowChange, RowDelta } from '../workbook/row-delta.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import type { CellInput, WorkbookOp } from '../store/ops.ts';
import { FORMULA_FACT_RULE, partHasFormula, workbookHasFormula } from '../store/calc.ts';
import { ARRAY_FACT_RULE, arrayFormulaIn, arrayRangeCount } from '../store/cells.ts';
import {
  BLOCKED_CELL_RULE,
  MASTER_CELL_RULE,
  clearBlocker,
  clearRangeBlocker,
  type RangeBox,
} from '../store/clear-range.ts';
import { derivedFact, type RowDeltaSource, type RowFactRule } from '../store/row-facts.ts';

export const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const X14 = 'urn:example:x14';
export const SHEET = 'S';

// ---------------------------------------------------------------- generated workbooks

export interface BookSpec {
  /** Data rows of sheet S, each with `cols` numbers from column A. */
  readonly rows: number;
  readonly cols?: number;
  /** Formulas, masters, blocked cells and unknown content in the first rows. */
  readonly rich?: boolean;
  /** One ordinary formula in A1 and no other formula. */
  readonly oneFormula?: boolean;
  /** Other worksheets of 10 x 5 numbers that no edit touches. */
  readonly otherSheets?: number;
  readonly protectedSheet?: boolean;
}

export const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
export const colName = (i: number): string =>
  i < 26 ? COLS[i]! : COLS[Math.floor(i / 26) - 1]! + COLS[i % 26]!;

/** The special cells of a rich row, by 1-based row: they replace the numbers at their column. */
export function richCells(n: number): Map<string, string> {
  const out = new Map<string, string>();
  // A shared formula over C1:C10 (master and children) and an orphan child with no master.
  out.set(
    'C',
    n === 1
      ? '<c r="C1"><f t="shared" ref="C1:C10" si="0">A1+B1</f><v>2</v></c>'
      : n <= 10
        ? `<c r="C${n}"><f t="shared" si="0"/><v>2</v></c>`
        : c(`C${n}`, n)
  );
  if (n === 5) out.set('E', '<c r="E5"><f t="shared" si="7"/><v>1</v></c>');
  if (n % 3 === 0) out.set('D', c(`D${n}`, n * 2, { f: `B${n}*2` }));
  // An array formula F1:F2 and a master whose reference is not one range.
  if (n === 1) out.set('F', '<c r="F1"><f t="array" ref="F1:F2">A1:A2*2</f><v>2</v></c>');
  if (n === 4) out.set('F', '<c r="F4"><f t="array" ref="F4:F4:F5">1</f><v>1</v></c>');
  // A cell value in an element of another namespace: a clear of it is refused.
  if (n === 7) out.set('B', '<c r="B7"><v>2</v><e:w xmlns:e="urn:example:e"><v>3</v></e:w></c>');
  // A formula inside `mc:AlternateContent` in a cell.
  if (n === 8)
    out.set(
      'E',
      `<c r="E8"><mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}">` +
        '<mc:Choice Requires="x14"><f>1+1</f><v>2</v></mc:Choice>' +
        '<mc:Fallback><f>1+1</f><v>2</v></mc:Fallback></mc:AlternateContent></c>'
    );
  return out;
}

export function sheetRows(spec: BookSpec): string {
  const cols = spec.cols ?? 6;
  const out: string[] = [];
  for (let n = 1; n <= spec.rows; n += 1) {
    const special = spec.rich && n <= 12 ? richCells(n) : new Map<string, string>();
    const cells: string[] = [];
    for (let x = 0; x < cols; x += 1) {
      const name = colName(x);
      if (spec.oneFormula && n === 1 && x === 0) cells.push(c('A1', 2, { f: '1+1' }));
      else cells.push(special.get(name) ?? c(`${name}${n}`, (n * 31 + x * 7) % 1000));
    }
    // Text, and an unknown extension list after the cells (`CT_Row`).
    if (spec.rich && n === 9)
      out.push(`<row r="9">${cells.join('')}<extLst><ext uri="urn:example:row"/></extLst></row>`);
    else out.push(row(n, cells));
  }
  return out.join('');
}

export function bookOf(spec: BookSpec): FixtureWorkbook {
  const others = Array.from({ length: spec.otherSheets ?? 0 }, (_, i) => ({
    name: `Other ${i + 1}`,
    rows: Array.from({ length: 10 }, (_, r) =>
      row(
        r + 1,
        Array.from({ length: 5 }, (_, x) => c(`${COLS[x]}${r + 1}`, r * 5 + x))
      )
    ).join(''),
  }));
  return {
    sheets: [
      {
        name: SHEET,
        rows: sheetRows(spec),
        ...(spec.rich
          ? {
              // A formula cell in an element of another namespace outside the cell table.
              beforeMerges:
                '<u:keep xmlns:u="urn:example:u"><c r="Z1"><f>1</f><v>1</v></c></u:keep>',
            }
          : {}),
        ...(spec.protectedSheet ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
      },
      ...others,
    ],
  };
}

export function openBook(spec: BookSpec): XlsxPackage {
  const read = readXlsx(buildXlsx(bookOf(spec)));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

export const sheetPart = (pkg: XlsxPackage, name = SHEET): XmlPart =>
  xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, name)!.partName)!;

/** A copy of a part with no cached fact and no row delta: a fresh read of the same content. */
export const freshCopy = (part: XmlPart): XmlPart => ({
  partName: `/fresh${part.partName}`,
  root: structuredClone(part.root),
  nextId: part.nextId,
});

// ---------------------------------------------------------------- a delta source for tests

/** The rows of `x:sheetData` by 1-based number, and its other children, or undefined. */
export function rowsOf(
  part: XmlPart
): { rows: Map<number, Element>; other: unknown[] } | undefined {
  const sd = child(part.root, 'x:sheetData');
  if (!sd) return undefined;
  const rows = new Map<number, Element>();
  const other: unknown[] = [];
  let last = 0;
  for (const n of sd.children) {
    if (n.type !== 'element' || n.kind !== 'row') {
      other.push(n);
      continue;
    }
    const r = attr(n, 'r');
    const at = r === undefined ? last + 1 : Number(r);
    if (!Number.isInteger(at) || at <= last) return undefined;
    rows.set(at, n);
    last = at;
  }
  return { rows, other };
}

/**
 * The row delta between two revisions, compared by identity, or undefined when anything but the
 * rows differs. Independent of `workbook/row-delta.ts`.
 */
export function rowDiff(prev: XmlPart, next: XmlPart): RowDelta | undefined {
  const a = prev.root.children;
  const b = next.root.children;
  const sdA = child(prev.root, 'x:sheetData');
  if (a.length !== b.length || !sdA) return undefined;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i] && a[i] !== sdA) return undefined;
  const ra = rowsOf(prev);
  const rb = rowsOf(next);
  if (!ra || !rb || ra.other.length !== rb.other.length) return undefined;
  if (ra.other.some((n, i) => n !== rb.other[i])) return undefined;
  const sdB = child(next.root, 'x:sheetData')!;
  const changes: RowChange[] = [];
  const keys = [...new Set([...ra.rows.keys(), ...rb.rows.keys()])].sort((x, y) => x - y);
  for (const r of keys) {
    const before = ra.rows.get(r);
    const after = rb.rows.get(r);
    if (before !== after)
      changes.push({ row: r, ...(before ? { before } : {}), ...(after ? { after } : {}) });
  }
  return { previous: prev, previousSheetData: sdA, sheetData: sdB, changes };
}

/** A copy of `prev` with the `x:sheetData` of `next`: the rows of `next`, the rest of `prev`. */
export function freshRows(prev: XmlPart, next: XmlPart): XmlPart {
  const sd = child(prev.root, 'x:sheetData')!;
  return {
    ...prev,
    root: {
      ...prev.root,
      children: prev.root.children.map((n) => (n === sd ? sheetDataOf(next) : n)),
    },
  };
}

export const sheetDataOf = (part: XmlPart): Element => child(part.root, 'x:sheetData')!;

export function openFixture(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** A delta source over the revisions that a test links, next to previous. */
export function linkedDeltas(
  links: WeakMap<XmlPart, XmlPart>,
  alter: (d: RowDelta) => RowDelta = (d) => d
): RowDeltaSource {
  return (next) => {
    const prev = links.get(next);
    if (!prev) return { miss: 'no-record' };
    const d = rowDiff(prev, next);
    return d ? alter(d) : { miss: 'not-verified' };
  };
}

// ---------------------------------------------------------------- fact comparison

export type Facts = {
  readonly formula: unknown;
  readonly blocked: unknown;
  readonly masters: unknown;
  readonly arrays: unknown;
};

/** The comparable content of each fact: cells as row, column and element identity. */
export const cellsView = (list: {
  readonly entries: Iterable<{ row: number; col: number; el: Element; rowEl: Element }>;
}) => [...list.entries].map((e) => [e.row, e.col, e.el.id, e.rowEl.id]);

export const formulaView = (f: ReturnType<typeof FORMULA_FACT_RULE.build>): boolean =>
  !f.exact || f.outside || f.rows > 0;

export const arraysView = (f: ReturnType<typeof ARRAY_FACT_RULE.build>) => ({
  ranges: [...f.items].flatMap((m) => (m.range ? [m.range] : [])),
  masters: f.items.length,
  unreadable: f.items.weight,
  items: [...f.items].map((m) => [m.row, m.col, m.unreadable]),
});

/** The caches of one derivation run. */
export interface FactCaches {
  formula: WeakMap<XmlPart, ReturnType<typeof FORMULA_FACT_RULE.build>>;
  blocked: WeakMap<XmlPart, ReturnType<typeof BLOCKED_CELL_RULE.build>>;
  masters: WeakMap<XmlPart, ReturnType<typeof MASTER_CELL_RULE.build>>;
  arrays: WeakMap<XmlPart, ReturnType<typeof ARRAY_FACT_RULE.build>>;
}

export const newCaches = (): FactCaches => ({
  formula: new WeakMap(),
  blocked: new WeakMap(),
  masters: new WeakMap(),
  arrays: new WeakMap(),
});

export interface Rules {
  formula: RowFactRule<ReturnType<typeof FORMULA_FACT_RULE.build>>;
  blocked: typeof BLOCKED_CELL_RULE;
  masters: typeof MASTER_CELL_RULE;
  arrays: typeof ARRAY_FACT_RULE;
}

export const RULES: Rules = {
  formula: FORMULA_FACT_RULE,
  blocked: BLOCKED_CELL_RULE,
  masters: MASTER_CELL_RULE,
  arrays: ARRAY_FACT_RULE,
};

/** The facts of a part through the caches and the delta source. */
export function derivedFacts(
  part: XmlPart,
  caches: FactCaches,
  deltas: RowDeltaSource,
  rules: Rules = RULES
): Facts {
  const index = sheetIndex(part);
  return {
    formula: formulaView(derivedFact(part, caches.formula, rules.formula, undefined, deltas)),
    blocked: cellsView(derivedFact(part, caches.blocked, rules.blocked, index, deltas)),
    masters: cellsView(derivedFact(part, caches.masters, rules.masters, index, deltas)),
    arrays: arraysView(derivedFact(part, caches.arrays, rules.arrays, index, deltas)),
  };
}

/** The facts of a part, each built from the whole part. */
export function builtFacts(part: XmlPart): Facts {
  const index = sheetIndex(part);
  return {
    formula: formulaView(FORMULA_FACT_RULE.build(part, 'no-record', undefined)),
    blocked: cellsView(BLOCKED_CELL_RULE.build(part, 'no-record', index)),
    masters: cellsView(MASTER_CELL_RULE.build(part, 'no-record', index)),
    arrays: arraysView(ARRAY_FACT_RULE.build(part, 'no-record', index)),
  };
}

// ---------------------------------------------------------------- seeded edit sequences

/** A small seeded generator (mulberry32), so each sequence is the same on every machine. */
export function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export type Step =
  | { readonly kind: 'ops'; readonly ops: readonly WorkbookOp[] }
  | { readonly kind: 'undo' }
  | { readonly kind: 'redo' };

export const set = (ref: string, value: CellInput): WorkbookOp => ({
  op: 'setCellValue',
  sheet: SHEET,
  ref,
  value,
});

/** One random step over the first `rows` rows and 8 columns, with rows past the end too. */
export function randomStep(next: () => number, rows: number): Step {
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(next() * xs.length)]!;
  const ref = () => `${COLS[Math.floor(next() * 8)]}${1 + Math.floor(next() * (rows + 3))}`;
  const k = next();
  if (k < 0.12) return { kind: 'undo' };
  if (k < 0.2) return { kind: 'redo' };
  if (k < 0.24)
    return {
      kind: 'ops',
      ops: [
        {
          op: pick(['insertRows', 'deleteRows'] as const),
          sheet: SHEET,
          start: 1 + Math.floor(next() * rows),
          count: 1,
        },
      ],
    };
  if (k < 0.32) {
    const top = 1 + Math.floor(next() * rows);
    const left = Math.floor(next() * 7);
    return {
      kind: 'ops',
      ops: [
        {
          op: 'clearValues',
          sheet: SHEET,
          ref: `${COLS[left]}${top}:${COLS[left + 1]}${top + 1}`,
        },
      ],
    };
  }
  const value = pick<CellInput>([
    { type: 'number', value: Math.floor(next() * 100) },
    { type: 'string', value: `t${Math.floor(next() * 5)}` },
    { type: 'formula', text: 'A1+1' },
    { type: 'empty' },
  ]);
  // Two writes in one transaction make a chain of two revisions now and then.
  if (k > 0.9)
    return { kind: 'ops', ops: [set(ref(), value), set(ref(), { type: 'number', value: 1 })] };
  return { kind: 'ops', ops: [set(ref(), value)] };
}

export function apply(store: WorkbookDocumentStore, step: Step): boolean {
  const r =
    step.kind === 'undo'
      ? store.undo()
      : step.kind === 'redo'
        ? store.redo()
        : store.transact(step.ops);
  return r.ok;
}

/** The box probes of the public reads: each row band, single cells, and the whole sheet. */
export const PROBES: readonly RangeBox[] = [
  [0, 0, MAX_ROWS - 1, MAX_COLS - 1],
  ...Array.from({ length: 16 }, (_, r): RangeBox => [r, 0, r, 25]),
  [0, 5, 0, 5],
  [1, 5, 1, 5],
  [3, 5, 4, 5],
  [6, 1, 6, 1],
  [0, 2, 0, 2],
  [0, 0, 11, 7],
];

/** The answers of the public reads of the store for a part. */
export function publicReads(pkg: XlsxPackage, part: XmlPart) {
  return {
    formula: partHasFormula(part),
    workbook: workbookHasFormula(pkg),
    count: arrayRangeCount(part),
    arrays: PROBES.map((b) => arrayFormulaIn(part, ...b) ?? null),
    clear: PROBES.map((b) => clearRangeBlocker(part, SHEET, b) ?? null),
    blocked: PROBES.map((b) => clearBlocker(part, SHEET, b) ?? null),
  };
}

/** The same reads on fresh copies of every sheet part, with no cached fact. */
export function freshReads(pkg: XlsxPackage) {
  const parts = new Map(pkg.parts);
  for (const [name, p] of pkg.parts)
    if (p.kind === 'xml' && p.xml.root.local === 'worksheet')
      parts.set(name, { kind: 'xml', partName: name, xml: freshCopy(p.xml) });
  const copy: XlsxPackage = { parts };
  return publicReads(copy, sheetPart(copy));
}
