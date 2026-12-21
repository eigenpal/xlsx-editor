/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A save keeps x:f and writes only the proven x:v (CT_CellFormula and ST_Xstring,
// ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96). A cell shares only with both @si
// and @t="shared". Use supplied results and inspect the saved XML independently.
import { expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  calculate,
  edit,
  ledgerOf,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import type { SuppliedResult } from '../../workbook-results/types';
import { sharedMasterOf, snapshotCellSource } from '../../workbook-source/sheet-reader';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { saveWorkbookCopy } from '../save-copy';
import { inspect } from './reopen-inspect.test';

function book(master: string, child: string) {
  const rows = row(1, [
    c('A1', 2),
    c('B1', 4),
    `<c r="C1"><f t="shared" si="${master}" ref="C1:E1">_x0041_1*2</f><v>0</v></c>`,
    `<c r="D1"><f t="shared" si="${child}">99</f><v>99</v></c>`,
    '<c r="E1"><f t="shared">_x0042_1+2</f><v>0</v></c>',
    c('F1', 0, { f: 'A1*3' }),
  ]);
  return buildXlsx({ sheets: [{ name: 'Inputs', rows }] });
}

function result(col: number, formula: string, value: number): SuppliedResult {
  return { sheet: 'Inputs', row: 0, col, formula, result: { kind: 'number', value } };
}

function prepared(master: string, child: string) {
  const w = writerOf(book(master, child));
  const ledger = ledgerOf(w);
  edit(w, 'A1', { type: 'number', value: 3 });
  ledger.observe(w.view()!);
  const first = calculate(ledger, [
    result(2, 'A1*2', 6),
    result(3, 'B1*2', 8),
    result(4, 'B1+2', 6),
    result(5, 'A1*3', 9),
  ]);
  return { w, ledger, first };
}

test.each([
  ['07', '7'],
  [' +7 ', '007'],
  ['-0', ' +00 '],
  ['4294967295', '+04294967295'],
])('the group %s / %s keeps its formulas and verified results on reopen', (master, child) => {
  const { w, ledger, first } = prepared(master, child);
  const before = w.checkpoint()!.bytes;
  const saved = saveWorkbookCopy(w, ledger, { kind: 'plain', unattended: false });
  if (!saved.ok) throw new Error(saved.stage);
  expect(saved).toMatchObject({ written: 4, incomplete: false, refused: [] });
  expect(saved.results).toBe(first.identity);
  const { cells, problems } = inspect(saved.bytes);
  expect(problems).toEqual([]);
  expect(cells.get('Inputs!C1')).toMatchObject({ f: '_x0041_1*2', si: master, v: '6' });
  expect(cells.get('Inputs!D1')).toMatchObject({ f: '99', si: child, v: '8' });
  expect(cells.get('Inputs!E1')).toMatchObject({ f: '_x0042_1+2', si: null, v: '6' });
  expect(cells.get('Inputs!F1')).toMatchObject({ f: 'A1*3', ft: null, v: '9' });
  const reopened = openWorkbookSnapshot(saved.bytes);
  if (!reopened.ok) throw new Error(reopened.refusal);
  const source = snapshotCellSource(reopened.snapshot)!;
  expect(source.cell('Inputs', 0, 3)).toMatchObject({
    text: 'B1*2',
    stored: { kind: 'number', value: 8 },
  });
  expect(sharedMasterOf(source, 'Inputs', 0, 3)).toEqual({ row: 0, col: 2 });
  expect(source.cell('Inputs', 0, 4)).toMatchObject({ type: 'shared', text: 'B1+2' });
  expect(sharedMasterOf(source, 'Inputs', 0, 4)).toBeUndefined();
  expect(w.checkpoint()!.bytes).toEqual(before);
});

test('a rejected batch preserves the proof and a replaced child rejects the old result', () => {
  const { w, ledger, first } = prepared('7', ' +07 ');
  const before = w.view();
  const checkpoint = w.checkpoint()!.bytes;
  const editAt = (ref: string) => ({
    op: 'setCellValue' as const,
    sheet: 'Inputs',
    ref,
    value: { type: 'number' as const, value: 12 },
  });
  expect(
    w.prepare({
      kind: 'edit',
      baseRevision: w.revision,
      ops: [editAt('C1'), editAt('XFE1')],
      selectionBefore: null,
      selectionAfter: null,
    })
  ).toMatchObject({ ok: false, storeCode: 'bad-reference' });
  expect(w.view()).toBe(before);
  expect(w.checkpoint()!.bytes).toEqual(checkpoint);
  expect(ledger.published()).toBe(first);
  expect(ledger.status().current).toBe(true);
  edit(w, 'D1', { type: 'formula', text: 'B1*3' });
  ledger.observe(w.view()!);
  expect(ledger.request().ok).toBe(true);
  const run = ledger.begin();
  if (!run.ok) throw new Error(run.code);
  expect(ledger.stage(run.ticket, [result(3, 'B1*2', 8)])).toEqual({
    ok: false,
    code: 'wrong-formula',
  });
  expect(ledger.publish(run.ticket)).toEqual({ ok: false, code: 'run-ended' });
  const saved = saveWorkbookCopy(w, ledger, { kind: 'stale-save', unattended: false });
  if (!saved.ok) throw new Error(saved.stage);
  expect(saved).toMatchObject({ incomplete: true, previous: 3 });
  const { cells, problems } = inspect(saved.bytes);
  expect(problems).toEqual([]);
  expect(cells.get('Inputs!D1')).toMatchObject({ f: 'B1*3', si: null, v: null });
});

test('two spellings of a duplicate master block both publication and a master edit', () => {
  const rows = row(1, [
    c('A1', 2),
    '<c r="B1"><f t="shared" si="07" ref="B1:C1">A1*2</f><v>4</v></c>',
    '<c r="C1"><f t="shared" si="7"/><v>8</v></c>',
    '<c r="D1"><f t="shared" si=" +7 " ref="D1">A1*3</f><v>6</v></c>',
  ]);
  const w = writerOf(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
  const ledger = ledgerOf(w);
  const before = w.view();
  const bytes = w.checkpoint()!.bytes;
  expect(ledger.request().ok).toBe(true);
  const run = ledger.begin();
  if (!run.ok) throw new Error(run.code);
  expect(ledger.stage(run.ticket, [result(2, 'B1*2', 8)])).toEqual({
    ok: false,
    code: 'not-formula',
  });
  expect(ledger.published()).toBeNull();
  expect(
    w.prepare({
      kind: 'edit',
      baseRevision: w.revision,
      ops: [
        { op: 'setCellValue', sheet: 'Inputs', ref: 'B1', value: { type: 'number', value: 4 } },
      ],
      selectionBefore: null,
      selectionAfter: null,
    })
  ).toMatchObject({ ok: false, storeCode: 'shared-formula' });
  expect(w.view()).toBe(before);
  expect(w.checkpoint()!.bytes).toEqual(bytes);
});
