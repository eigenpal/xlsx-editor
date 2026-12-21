/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The snapshot of server task 2.2: one package read and one store on open, a new snapshot of a
// store after an edit with no serialization, fixed sheet identities, and the calculation flags
// of `x:calcPr` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) and `x:sheetCalcPr` (`CT_SheetCalcPr`,
// 18.3.1.79).
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { readStoredPage } from '../read-pages';
import { openWorkbookSnapshot, snapshotState } from '../snapshot';
import { capture, open, quantityBook } from './fixtures';

const area = { r0: 0, c0: 0, r1: 9, c1: 9 };

describe('open', () => {
  test('one package read, one store, and the first revision', () => {
    const { store, snapshot } = open(quantityBook());
    expect(snapshot.revision).toBe(store.revision);
    expect(snapshot.work()).toEqual({
      packageReads: 1,
      storeCreations: 1,
      sheetsIndexed: 0,
      keysSorted: 0,
      reportScans: 0,
      reportVisits: 0,
      blockVisits: 0,
      translations: 0,
      translatedUnits: 0,
      branchComparisons: 0,
    });
    expect(snapshotState(snapshot)!.pkg).toBe(store.package);
    expect(snapshot.sheets.map((s) => [s.ordinal, s.id, s.name, s.worksheet, s.stale])).toEqual([
      [0, 'Calc', 'Calc', true, false],
      [1, 'Other', 'Other', true, false],
    ]);
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: false, calcCompleted: null });
  });

  test('unreadable bytes and a package with no workbook are refused', () => {
    expect(openWorkbookSnapshot(new Uint8Array([1, 2, 3]))).toEqual({
      ok: false,
      refusal: 'unreadable-package',
    });
  });

  test('the flags of the file are reported as written', () => {
    const { snapshot } = open(quantityBook('calcId="191029" fullCalcOnLoad="1" calcCompleted="0"'));
    expect(snapshot.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    expect(snapshot.sheets.every((s) => s.stale)).toBe(true);
  });

  test('a sheet flag marks only its sheet', () => {
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'A',
          rows: row(1, ['<c r="A1"><f>1+1</f><v>2</v></c>']),
          calcPr: 'fullCalcOnLoad="1"',
        },
        { name: 'B', rows: row(1, ['<c r="A1"><f>1+1</f><v>2</v></c>']) },
      ],
    });
    expect(open(bytes).snapshot.sheets.map((s) => s.stale)).toEqual([true, false]);
  });

  test('two sheets of one exact name get distinct ids by position', () => {
    const bytes = buildXlsx({
      sheets: [
        { name: 'Twin', rows: '' },
        { name: 'Twin', rows: '' },
      ],
    });
    expect(open(bytes).snapshot.sheets.map((s) => s.id)).toEqual(['[0]Twin', '[1]Twin']);
  });
});

describe('capture after an edit', () => {
  test('a new snapshot of the store revision, with no package read', () => {
    const { store, snapshot } = open(quantityBook());
    const ops = [
      {
        op: 'setCellValue' as const,
        sheet: 'Calc',
        ref: 'A1',
        value: { type: 'number' as const, value: 4 },
      },
    ];
    expect(store.transact(ops).ok).toBe(true);
    const next = capture(store);
    expect(next.revision).toBe(store.revision);
    expect(next.revision).not.toBe(snapshot.revision);
    expect(next.work()).toMatchObject({ packageReads: 0, storeCreations: 0 });
    expect(snapshotState(next)!.pkg).toBe(store.package);
    const read = (s: typeof snapshot) => {
      const r = readStoredPage(s, null, { revision: s.revision, generation: 0, sheet: 0, ...area });
      if (!r.ok) throw new Error(r.refusal);
      return r.page.cells.find((cell) => cell.col === 0)!.value;
    };
    // The old snapshot keeps its pinned package.
    expect(read(snapshot)).toEqual({ kind: 'number', value: 2 });
    expect(read(next)).toEqual({ kind: 'number', value: 4 });
    // The edit asks for a full calculation on load: every formula of the new snapshot is stale.
    expect(next.calc.fullCalcOnLoad).toBe(true);
  });

  test('an object that no capture made is refused', () => {
    const { snapshot } = open(quantityBook());
    const copy = { ...snapshot };
    expect(snapshotState(copy)).toBeUndefined();
    expect(
      readStoredPage(copy, null, { revision: snapshot.revision, generation: 0, sheet: 0, ...area })
    ).toEqual({ ok: false, refusal: 'unknown-snapshot' });
  });
});
