// Workbooks, edit lists and charge checks of the history tests (`history-retention.test.ts`,
// `history-moves.test.ts`). `boundOf` is an independent bound of the charge of an entry: a walk
// over every node of the package after the edit, with no code of `history-charge.ts`.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4) in `x:sheetData` (`CT_SheetData`, 18.3.1.80).

import { expect } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { HistoryOp, WorkbookOp } from '../store/ops.ts';
import { applyOps } from '../store/ops.ts';
import { CHARGE_FACTOR, historyTestRecorder, inverseCharge } from '../store/history-charge.ts';
import type { Element, Node } from '../package/tree.ts';

export const history = historyTestRecorder();

export const COLS = 'ABCDEFGHIJ';

/** A sheet of `rows` rows of 10 numbers, with `strings` shared strings. */
export function workbook(rows: number, strings = 2): XlsxPackage {
  let xml = '';
  for (let r = 1; r <= rows; r += 1)
    xml += row(
      r,
      Array.from({ length: 10 }, (_, k) => c(`${COLS[k]}${r}`, r * 10 + k))
    );
  const read = readXlsx(
    buildXlsx({
      sheets: [{ name: 'S', rows: xml }],
      strings: Array.from({ length: strings }, (_, i) => `s${i}`),
    })
  );
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

/**
 * Sheets S and T of `rows` rows with one number each, and a dimension of A1:A2; with `strings`,
 * a shared string table of those items.
 */
export function oneColumn(rows: number, strings?: string[]): XlsxPackage {
  const read = readXlsx(
    buildXlsx({
      sheets: ['S', 'T'].map((name) => ({
        name,
        dimension: 'A1:A2',
        rows: Array.from({ length: rows }, (_, i) => row(i + 1, [c(`A${i + 1}`, i + 1)])).join(''),
      })),
      ...(strings ? { strings } : {}),
    })
  );
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

export const value = (ref: string, v: number | string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v },
});

/** Values for the rows `top` to `top + rows - 1`, columns A to J. */
export function block(top: number, rows: number, seed: number): WorkbookOp[] {
  const ops: WorkbookOp[] = [];
  for (let r = top; r < top + rows; r += 1)
    for (let k = 0; k < 10; k += 1) ops.push(value(`${COLS[k]}${r}`, seed * 1e6 + r * 10 + k));
  return ops;
}

/** The sheet part as text: equal text, equal content. */
export const sheetText = (pkg: XlsxPackage) =>
  serializeXmlPart(xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!);

/** The charge of the entry of `ops` on `pkg` after each move, and the package after them. */
export function chargeOf(
  pkg: XlsxPackage,
  ops: WorkbookOp[]
): { charge: number; redo: number; again: number; redoAgain: number; after: XlsxPackage } {
  const r = applyOps(pkg, ops);
  if (!r.ok) throw new Error(`refused: ${r.rejection.code}`);
  const charge = inverseCharge(r.inverse, r.pkg);
  return {
    charge: charge.undo,
    redo: charge.redo,
    again: charge.again,
    redoAgain: charge.redoAgain,
    after: r.pkg,
  };
}

/**
 * An independent bound of the undo charge of `inverse` against `after`: every node that the ops
 * reach and `after` does not, once, with each of its lists and attributes charged whole. The
 * root of each part that the ops hold, and its `x:sheetData`, `x:dimension` and `x:calcPr`, are
 * charged whole even when `after` holds them: an undo or a redo copies them. Those three are
 * charged whole for each root that holds them; the nodes below them, once.
 */
export function boundOf(inverse: readonly HistoryOp[], after: XlsxPackage): number {
  const seen = new Set<object>();
  const mark = (x: Node) => {
    if (seen.has(x)) return;
    seen.add(x);
    if (x.type === 'element') for (const k of x.children) mark(k);
  };
  for (const part of after.parts.values()) if (part.kind === 'xml') mark(part.xml.root);
  const text = (t: string) => 32 + 2 * t.length;
  const lists = (k: number) => 32 + 8 * k;
  let bound = lists(inverse.length);
  const add = (x: Node) => {
    if (seen.has(x)) return;
    seen.add(x);
    bound += text(x.id);
    if (x.type === 'text') {
      bound += 48 + text(x.value);
      return;
    }
    bound += 112 + lists(x.attrs.length) + lists(x.children.length) + lists(x.nsDecls.length);
    for (const a of x.attrs) bound += 64 + text(a.value);
    for (const k of x.children) add(k);
  };
  const whole = (x: Element) =>
    text(x.id) +
    112 +
    lists(x.attrs.length) +
    lists(x.children.length) +
    lists(x.nsDecls.length) +
    x.attrs.reduce((sum, a) => sum + 64 + text(a.value), 0);
  const shells = new Set<Element>();
  const root = (x: Element) => {
    if (shells.has(x)) return;
    shells.add(x);
    bound += whole(x);
    for (const k of x.children)
      if (k.type === 'element' && ['sheetData', 'dimension', 'calcPr'].includes(k.local)) {
        bound += whole(k);
        if (shells.has(k)) continue;
        shells.add(k);
        for (const g of k.children) add(g);
      } else add(k);
  };
  for (const op of inverse) {
    bound += 64;
    if (op.op === 'restoreRow') {
      if (op.node) add(op.node);
    } else if (op.op === 'restoreParts') {
      bound += lists(op.parts.length);
      for (const p of op.parts) {
        bound += 64;
        if (p.part?.kind === 'xml') root(p.part.xml.root);
        else if (p.part) bound += p.part.bytes.byteLength;
      }
    } else if (op.op === 'restoreStyles') {
      if (op.part) root(op.part.root);
    } else bound += 2 * JSON.stringify(op).length;
  }
  return Math.ceil(bound * CHARGE_FACTOR);
}

/**
 * Commits `ops` on a free store, then moves the entry four times. Each move leaves the history
 * holding the charge of the entry after that move: `redo` after the first undo, `redoAgain`
 * after the second, and `again` after each redo. The label and the reference edit are charged the
 * same after each move; the store rounds them up with the content, so each byte count can differ
 * from the content charge by 1. The store can reuse the charge of the commit, so the same moves
 * outside a store charge the entry again after each one.
 */
export function movesOf(pkg: XlsxPackage, ops: WorkbookOp[]): void {
  const { charge, redo, again, redoAgain } = chargeOf(pkg, ops);
  const expected = [redo, again, redoAgain, again];
  let at = applyOps(pkg, ops);
  const fresh = expected.map(() => {
    if (at.ok) at = applyOps(at.pkg, at.inverse, true);
    if (!at.ok) throw new Error(`refused: ${at.rejection.code}`);
    return inverseCharge(at.inverse, at.pkg).undo;
  });
  expect({ ops, fresh }).toEqual({ ops, fresh: expected });
  const store = new WorkbookDocumentStore(pkg);
  expect(store.transact(ops, { label: 'step' }).ok).toBe(true);
  const meta = history.of(store).bytes - charge;
  const bytes: number[] = [];
  for (const move of ['undo', 'redo', 'undo', 'redo'] as const) {
    const result = store[move]();
    expect({ ops, move, result }).toEqual({
      ops,
      move,
      result: expect.objectContaining({ ok: true }),
    });
    bytes.push(history.of(store).bytes - meta);
  }
  const off = bytes.map((b, i) => Math.abs(b - expected[i]!) > 1);
  expect({ ops, bytes, expected, off }).toEqual({
    ops,
    bytes,
    expected,
    off: [false, false, false, false],
  });
}
