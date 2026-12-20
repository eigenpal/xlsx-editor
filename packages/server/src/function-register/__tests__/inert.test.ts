/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Stored x:c (CT_Cell), x:f (CT_CellFormula) and x:v (ST_Xstring), ECMA-376
// Part 1, 18.3.1.4, 18.3.1.40 and 18.3.1.96. None of these synthetic formulas
// leaves the in-memory workbook. An unrelated edit must retain the spelling.
import { expect, test } from 'bun:test';
import { saveXlsx } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { open } from '../../workbook-source/__tests__/fixtures';
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { unsupported } from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import { RunCounter, resolveEngineLimits } from '../../formula-engine/engine-limits';
import { evaluateTree } from '../../formula-engine/evaluate';
import { FUNCTIONS } from '../../formula-engine/functions';
import { nameResolver } from '../../formula-engine/names';
import { rangeReader } from '../../formula-engine/range-reads';
import { memorySource } from '../../formula-engine/__tests__/memory-source';

function refuse(name: string) {
  const at = { sheet: 'S', row: 0, col: 1 };
  for (const spelling of [name, '_xlfn.' + name.toLowerCase()]) {
    const read = parseFormulaText(spelling + '(A1)');
    if (!read.ok) throw Error(spelling);
    const source = memorySource([{ name: 'S', cells: { A1: 12 } }]);
    const counter = new RunCounter(resolveEngineLimits());
    const names = nameResolver({ source, sheet: 'S', counter });
    const references = rangeReader({ source, ...at, counter, name: names.resolve });
    // Even an extra entry for ordinary numeric work cannot enable this call.
    const functions = new Map([[name, FUNCTIONS.get('ABS')!]]);
    const result = evaluateTree(read.tree, { ...at, counter, references, functions });
    expect(result).toEqual(unsupported('function-not-calculated', name));
    expect(counter.steps).toBe(1);
    expect(source.calls.cell + source.calls.cells + source.calls.positions).toBe(0);
  }
}
function preserve(name: string) {
  const text = '_xlfn.' + name.toLowerCase() + '(A1)';
  const { store, snapshot } = open(
    buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 12), c('B1', 27, { f: text })]) }],
      calcPr: 'calcMode="manual"',
    })
  );
  const cell = { text, stored: { kind: 'number', value: 27 } };
  expect(snapshotCellSource(snapshot)!.cell('S', 0, 1)).toMatchObject(cell);
  expect(
    store.transact([
      { op: 'setCellValue', sheet: 'S', ref: 'C1', value: { type: 'number', value: 8 } },
    ]).ok
  ).toBe(true);
  const reopened = snapshotCellSource(open(saveXlsx(store.saveCopy())).snapshot)!;
  expect(reopened.cell('S', 0, 1)).toMatchObject(cell);
  expect(reopened.cell('S', 0, 2)).toEqual({ kind: 'number', value: 8 });
}

test('CALL stays inert', () => refuse('CALL'));
test('CALL survives an unrelated edit', () => preserve('CALL'));
test('HYPERLINK stays inert', () => refuse('HYPERLINK'));
test('HYPERLINK survives an unrelated edit', () => preserve('HYPERLINK'));
test('REGISTER.ID stays inert', () => refuse('REGISTER.ID'));
test('REGISTER.ID survives an unrelated edit', () => preserve('REGISTER.ID'));
test('RTD stays inert', () => refuse('RTD'));
test('RTD survives an unrelated edit', () => preserve('RTD'));
test('WEBSERVICE stays inert', () => refuse('WEBSERVICE'));
test('WEBSERVICE survives an unrelated edit', () => preserve('WEBSERVICE'));

test('PY stays inert', () => refuse('PY'));
test('PY survives an unrelated edit', () => preserve('PY'));
