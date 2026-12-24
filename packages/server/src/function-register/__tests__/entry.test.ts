/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Use a single cell argument to check spellings and storage, independent
// of each argument contract. ECMA-376 Part 1, 18.17.2.4, 18.3.1.40
// (x:f, CT_CellFormula) and 18.3.1.96 (x:v, ST_Xstring).
import { expect, test } from 'bun:test';
import { extensionExamples } from '../../../../../scripts/function-register/extension-examples';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { open } from '../../workbook-source/__tests__/fixtures';
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { valuesBook, writerOf } from '../../workbook-results/__tests__/results-fixtures';
import { unsupported } from '../../formula/formula-values';
import { parseFormulaText } from '../../formula/parser';
import { RunCounter, resolveEngineLimits } from '../../formula-engine/engine-limits';
import { evaluateTree } from '../../formula-engine/evaluate';
import { nameResolver } from '../../formula-engine/names';
import { rangeReader } from '../../formula-engine/range-reads';
import { memorySource } from '../../formula-engine/__tests__/memory-source';
import { INVENTORY, STORED_HELPERS, INVESTIGATIONS } from '../index';

const op = (ref: string, text: string) =>
  ({ op: 'setCellValue', ref, sheet: 'Inputs', value: { type: 'formula', text } }) as const;
const selection = { selectionBefore: null, selectionAfter: null };

test('a writer saves each standard call as entered without inventing a result', () => {
  const names = INVENTORY.filter((r) => r.definition !== 'extension').map((r) => r.name);
  const w = writerOf(valuesBook());
  const prepared = w.prepare({
    kind: 'edit',
    baseRevision: w.revision,
    ...selection,
    ops: names.map((name, i) => op('B' + (i + 1), name.toLowerCase() + '(a1)')),
  });
  if (!prepared.ok) throw Error(prepared.storeCode ?? prepared.code);
  expect(w.commit(prepared.ticket, { sequence: 1 }).ok).toBe(true);
  expect(w.history().entries).toBe(1);
  const source = snapshotCellSource(open(w.checkpoint()!.bytes).snapshot)!;
  expect(names).toHaveLength(356);
  for (const [i, name] of names.entries()) {
    const formula = source.cell('Inputs', i, 1);
    expect(formula).toMatchObject({ kind: 'formula', text: name + '(A1)' });
    if (formula.kind === 'formula') expect(formula.stored).toBeNull();
  }
  w.dispose();
});

test('the writer preserves the checked spelling of each additional call without a cached result', () => {
  const calls = [...extensionExamples];
  expect(calls).toHaveLength(132);
  const w = writerOf(valuesBook());
  try {
    const prepared = w.prepare({
      kind: 'edit',
      baseRevision: w.revision,
      ...selection,
      ops: calls.map(([name, args], i) => op('D' + (i + 1), name.toLowerCase() + args)),
    });
    if (!prepared.ok) throw Error(prepared.storeCode ?? prepared.code);
    expect(w.commit(prepared.ticket, { sequence: 1 }).ok).toBe(true);
    expect(w.history().entries).toBe(1);
    const source = snapshotCellSource(open(w.checkpoint()!.bytes).snapshot)!;
    for (const [i, [name, args]] of calls.entries()) {
      const prefix = name === 'FILTER' || name === 'SORT' ? '_xlfn._xlws.' : '_xlfn.';
      const text = prefix + name + args.replace('a1', 'A1');
      expect(source.cell('Inputs', i, 3)).toMatchObject({ kind: 'formula', text, stored: null });
    }
  } finally {
    w.dispose();
  }
});

test('the writer rechecks new calls and keeps stored prefixes on a refused batch', () => {
  const existing = [
    '_xlfn.LET(_xlpm.x,1,_xlpm.x)',
    '_xlfn._xlws.FILTER(A1:A2,A1:A2)',
    '\u017Fum(A1)',
  ];
  const w = writerOf(
    buildXlsx({
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [c('A1', 9), ...existing.map((f, i) => c('BCD'[i] + '1', 1, { f }))]),
        },
      ],
    })
  );
  for (const name of [
    ...INVENTORY.filter((r) => r.definition === 'extension').map((r) => r.name),
    ...[...STORED_HELPERS, ...INVESTIGATIONS].map((r) => r.name),
    '_xlfn.LET',
    '_xlws.SUM',
    '_xlpm.x',
    '\u017Fum',
    '\u0131F',
    '_xlfn._xlfn.SUM',
  ]) {
    // A malformed extension must refuse the whole batch. RANDARRAY
    // accepts an empty argument list, so use a sixth argument there.
    const args = name === 'RANDARRAY' ? '(1,1,1,1,1,1)' : '()';
    const prepared = w.prepare({
      kind: 'edit',
      baseRevision: w.revision,
      ...selection,
      ops: [op('A1', '1+2'), op('B1', name + args)],
    });
    expect(prepared).toMatchObject({
      ok: false,
      code: 'store-refused',
      storeCode: name.startsWith('.') ? 'unreadable-formula' : 'unsupported-function',
    });
    expect([w.state, w.revision, w.storeRevision, w.history().entries]).toEqual(['ready', 1, 0, 0]);
  }
  const source = snapshotCellSource(open(w.checkpoint()!.bytes).snapshot)!;
  expect(source.cell('Inputs', 0, 0)).toEqual({ kind: 'number', value: 9 });
  for (const [i, text] of existing.entries())
    expect(source.cell('Inputs', 0, i + 1)).toMatchObject({
      kind: 'formula',
      text,
      stored: { kind: 'number', value: 1 },
    });
  w.dispose();
});

test('a recognized spelling with no calculation handler never reads its argument', () => {
  // ACOS (18.17.7.4) is legal input even with an empty handler table.
  const read = parseFormulaText('ACOS(A1)');
  if (!read.ok) throw Error(read.problem);
  const source = memorySource([{ name: 'Inputs', cells: { A1: 1 } }]);
  const counter = new RunCounter(resolveEngineLimits());
  const at = { sheet: 'Inputs', row: 0, col: 1 };
  const names = nameResolver({ source, sheet: at.sheet, counter });
  const references = rangeReader({ source, ...at, counter, name: names.resolve });
  expect(evaluateTree(read.tree, { ...at, counter, references, functions: new Map() })).toEqual(
    unsupported('function-not-calculated', 'ACOS')
  );
  expect(source.calls.cell + source.calls.cells + source.calls.positions).toBe(0);
});
