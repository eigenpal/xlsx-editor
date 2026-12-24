// The history charge of an edit that creates the styles part (change
// `workbook-action-performance`, task 4.3). The first format of a workbook with no styles part
// creates the part, its workbook relationship and its content type override. The undo removes them,
// and the redo entry then holds the part. Each move here holds the charge that the commit
// predicted, for the newest entry and for older ones, alone and in a batch, also under a limit
// that the entry only just fits. Each move gives back the same package.
//
// The content, by ECMA-376: the Styles part (Part 1, 12.3.20) with the root `x:styleSheet`
// (`CT_Stylesheet`, 18.8.39), the target of a relationship from the Workbook part; the
// Relationships part of the workbook (Part 2, 6.5.2.3); the `Override` of the content types
// (`CT_Override`, Part 2, 7.2.3.2.5).

import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  canonicalPackageFingerprint,
  CONTENT_TYPES_PART,
  readXlsx,
  relsPartName,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { inverseCharge } from '../store/history-charge.ts';
import { applyOps, type HistoryOp, type WorkbookOp } from '../store/ops.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { boundOf, chargeOf, history, movesOf, oneColumn, value } from './history-charge-helpers.ts';

const probe = workProbeTestRecorder();

/** `pkg` with no styles part: no relationship and no content type names one. */
function bare(pkg: XlsxPackage): XlsxPackage {
  const r = applyOps(pkg, [{ op: 'restoreStyles', part: null }], true);
  if (!r.ok || workbookIndex(r.pkg)!.stylesPart) throw new Error('the styles part stayed');
  return r.pkg;
}

/** Sheets S and T with a formula in S and a calculation chain, with no styles part. */
function chained(): XlsxPackage {
  const read = readXlsx(
    buildXlsx({
      sheets: ['S', 'T'].map((name) => ({
        name,
        rows: row(1, [c('A1', 1), name === 'S' ? c('B1', 2, { f: 'A1*2' }) : '']),
      })),
      extraParts: [
        [
          'xl/calcChain.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml',
          new TextEncoder().encode(
            '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>'
          ),
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain',
        ],
      ],
    })
  );
  if (!read.ok) throw new Error('the workbook did not read');
  return bare(read.pkg);
}

const format = (ref: string, patch: object = { bold: true }): WorkbookOp => ({
  op: 'applyFormat',
  sheet: 'S',
  ref,
  patch,
});
const add = (name = 'N'): WorkbookOp => ({ op: 'addSheet', name, index: 1 });
const drop: WorkbookOp = { op: 'deleteSheet', sheet: 'T' };
const italic = { italic: true };

const largest = (pkg: XlsxPackage, ops: WorkbookOp[]): number => {
  const c = chargeOf(pkg, ops);
  return Math.max(c.charge, c.redo, c.again, c.redoAgain);
};

const CASES: readonly (readonly [string, WorkbookOp[]])[] = [
  ['a format', [format('A1')]],
  ['formats and a value', [format('A1'), value('A2', 4), format('A2', italic)]],
  ['a format of new cells', [format('C5:D9', { numberFormat: { code: '0.000' } })]],
  ['a format, then a sheet', [format('A1'), add()]],
  ['a sheet, then a format', [add(), format('A1')]],
  ['a format between two sheets', [add(), format('A1'), add('M'), format('A1', italic)]],
  ['a format, then a sheet delete', [format('A1'), drop]],
  ['a sheet delete, then a format', [drop, format('A1')]],
  ['a format and a text', [format('A1'), value('A2', 'text')]],
  ['a text and a format', [value('A2', 'text'), format('A2')]],
  ['a format and a rename', [format('A1'), { op: 'renameSheet', sheet: 'T', name: 'U' }]],
  ['a format and a merge', [format('A1'), { op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }]],
];

describe('the entry that creates the styles part', () => {
  const BOOKS: readonly (readonly [string, () => XlsxPackage])[] = [
    ['no shared string table', () => bare(oneColumn(3))],
    ['a shared string table', () => bare(oneColumn(3, ['s0']))],
    ['a calculation chain', chained],
  ];
  for (const [book, make] of BOOKS)
    test(`holds the predicted charge after each move: ${book}`, () => {
      for (const [name, ops] of CASES) {
        const pkg = make();
        const r = applyOps(pkg, ops);
        if (!r.ok) throw new Error(`${name}: ${r.rejection.code}`);
        // An independent walk of the held nodes bounds the charge on both stacks, and the redo entry
        // holds at least the styles part, with none of it in the package.
        const undone = applyOps(r.pkg, r.inverse, true);
        if (!undone.ok) throw new Error(`${name}: ${undone.rejection.code}`);
        expect(workbookIndex(undone.pkg)!.stylesPart).toBeUndefined();
        const styles = xmlPartOf(r.pkg, workbookIndex(r.pkg)!.stylesPart)!;
        const part: HistoryOp = { op: 'restoreStyles', part: styles };
        const alone = inverseCharge([part], undone.pkg).undo;
        const { charge, redo } = chargeOf(pkg, ops);
        expect({
          name,
          undo: charge <= boundOf(r.inverse, r.pkg),
          redo: redo <= boundOf(undone.inverse, undone.pkg),
          held: alone > 5_000 && redo > alone,
        }).toEqual({ name, undo: true, redo: true, held: true });
        movesOf(pkg, ops);
      }
    });

  test('an undo and a redo give back the same parts, which save and reopen', () => {
    const pkg = bare(oneColumn(3));
    const links = [relsPartName(workbookIndex(pkg)!.mainPart), CONTENT_TYPES_PART];
    const at = (p: XlsxPackage) => links.map((name) => p.parts.get(name));
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([format('A1')]).ok).toBe(true);
    const edited = store.package;
    const prints = [canonicalPackageFingerprint(pkg), canonicalPackageFingerprint(edited)];
    for (let round = 0; round < 3; round += 1) {
      expect(store.undo().ok).toBe(true);
      expect(canonicalPackageFingerprint(store.package)).toBe(prints[0]!);
      at(store.package).forEach((part, i) => expect(part).toBe(at(pkg)[i]!));
      expect(store.redo().ok).toBe(true);
      expect(canonicalPackageFingerprint(store.package)).toBe(prints[1]!);
      at(store.package).forEach((part, i) => expect(part).toBe(at(edited)[i]!));
    }
    const reopened = readXlsx(saveXlsx(store.package));
    expect(reopened.ok && workbookIndex(reopened.pkg)!.stylesPart).toBe('/xl/styles.xml');
  });

  test('older and newer entries keep their charges through each move', () => {
    // Each later entry holds content that it shares with the created parts: the workbook
    // relationships and the content types (a new sheet), or the style records (a format).
    const edits: WorkbookOp[][] = [
      [value('A1', 9)],
      [format('A1')],
      [add()],
      [format('A2', italic)],
      [value('A3', 8), format('A3', { underline: true })],
      [drop],
    ];
    const pkg = bare(oneColumn(4, ['s0']));
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 2 ** 30 });
    const steps: ReturnType<typeof chargeOf>[] = [];
    for (const ops of edits) {
      steps.push(chargeOf(store.package, ops));
      expect(store.transact(ops).ok).toBe(true);
    }
    // A sheet delete keeps its reference edit too, which each move charges the same.
    const sum = (undone: number) =>
      steps.reduce((w, s, i) => w + (i >= steps.length - undone ? s.redo : s.charge), 0);
    const meta = history.of(store).bytes - sum(0);
    const prints = [canonicalPackageFingerprint(store.package)];
    for (let round = 0; round < 3; round += 1) {
      for (let undone = 1; undone <= edits.length; undone += 1) {
        expect(store.undo().ok).toBe(true);
        const off = Math.abs(history.of(store).bytes - sum(undone) - meta);
        expect({ round, undone, exact: off <= 1 }).toEqual({ round, undone, exact: true });
        const print = canonicalPackageFingerprint(store.package);
        expect(print).toBe((prints[undone] ??= print));
      }
      expect(prints.at(-1)).toBe(canonicalPackageFingerprint(pkg));
      for (let undone = edits.length - 1; undone >= 0; undone -= 1) {
        expect(store.redo().ok).toBe(true);
        const off = Math.abs(history.of(store).bytes - sum(undone) - meta);
        expect({ round, undone, exact: off <= 1 }).toEqual({ round, undone, exact: true });
        expect(canonicalPackageFingerprint(store.package)).toBe(prints[undone]!);
      }
    }
    expect(history.of(store)).toMatchObject({ entries: edits.length, evicted: 0 });
  });
});

describe('a limit that the entry only just fits', () => {
  test('one byte less refuses the edit and changes nothing; the exact limit keeps each move', () => {
    for (const [name, ops] of CASES) {
      const pkg = bare(oneColumn(3, ['s0']));
      // The room for a later stale flag and the reference edit of a sheet op, which the content
      // charge does not have, are in the bytes that the refusal names.
      const probed = new WorkbookDocumentStore(pkg, { historyByteLimit: 1 }).transact(ops);
      if (probed.ok) throw new Error(`${name}: not refused`);
      const need = Number(/about (\d+) bytes/.exec(probed.rejection.detail)![1]);
      expect(need).toBeGreaterThanOrEqual(largest(pkg, ops));

      const tight = new WorkbookDocumentStore(pkg, { historyByteLimit: need - 1 });
      expect({ name, result: tight.transact(ops) }).toMatchObject({
        name,
        result: { ok: false, rejection: { code: 'history-limit' } },
      });
      expect(tight.package).toBe(pkg);
      expect([tight.revision, tight.canUndo, tight.canRedo]).toEqual([0, false, false]);

      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: need });
      expect(store.transact(ops).ok).toBe(true);
      for (const move of ['undo', 'redo', 'undo', 'redo', 'undo'] as const) {
        expect({ name, move, ok: store[move]().ok }).toEqual({ name, move, ok: true });
        const { bytes, entries, evicted } = history.of(store);
        expect({ name, move, fits: bytes <= need, entries, evicted }).toEqual({
          name,
          move,
          fits: true,
          entries: 1,
          evicted: 0,
        });
      }
    }
  });

  test('the undo of the creation drops older entries to make room for the part that it holds', () => {
    // Two values, then the first format. The redo entry holds the styles part, so with room for
    // that entry and one value, its undo drops the oldest value.
    const pkg = bare(oneColumn(3));
    const values = [chargeOf(pkg, [value('A2', 7)]).charge, chargeOf(pkg, [value('A3', 8)]).charge];
    const { redo } = chargeOf(pkg, [format('A1')]);
    const limit = redo + values[1]!;
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
    for (const op of [value('A2', 7), value('A3', 8), format('A1')])
      expect(store.transact([op]).ok).toBe(true);
    expect(history.of(store)).toMatchObject({ entries: 3, evicted: 0 });
    expect(store.undo().ok).toBe(true);
    expect(history.of(store)).toEqual({ bytes: limit, entries: 2, evicted: 1 });
    expect(store.undo().ok).toBe(true);
    expect([store.canUndo, store.canRedo]).toEqual([false, true]);
    expect(store.redo().ok && store.redo().ok).toBe(true);
    expect(workbookIndex(store.package)!.stylesPart).toBe('/xl/styles.xml');
  });
});

describe('the work of the charge', () => {
  test('a value edit reads the same with and without a styles part', () => {
    const work = [oneColumn(200), bare(oneColumn(200))].map((pkg) => {
      const store = new WorkbookDocumentStore(pkg);
      expect(store.transact([value('A1', 5)]).ok).toBe(true);
      expect(store.transact([value('A2', 6)]).ok).toBe(true);
      probe.reset();
      expect(store.transact([value('A3', 7)]).ok).toBe(true);
      for (const move of ['undo', 'undo', 'redo'] as const) expect(store[move]().ok).toBe(true);
      const { historyChargeNodes, historyChargeSlots, historyChargeReuses } = probe.snapshot();
      return { historyChargeNodes, historyChargeSlots, historyChargeReuses };
    });
    expect(work[1]).toEqual(work[0]!);
    expect(work[1]!.historyChargeReuses).toBe(1);
  });

  test('a `restoreStyles` that creates the part is charged for the part', () => {
    const pkg = oneColumn(3);
    const styles = xmlPartOf(pkg, workbookIndex(pkg)!.stylesPart)!;
    const op: HistoryOp = { op: 'restoreStyles', part: styles };
    const [shared, created] = [pkg, bare(pkg)].map((p) => inverseCharge([op], p));
    expect(created!.undo).toBeGreaterThan(shared!.undo + 1_000);
  });
});
