/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.2.2 (x:calcPr, CT_CalcPr), 18.18.4 (ST_CalcMode),
// 18.3.1.4 (x:c, CT_Cell), 18.3.1.40 (x:f, CT_CellFormula), 18.3.1.96 (x:v, ST_Xstring),
// 18.18.11 (ST_CellType) and 18.17.6.2. Only explicit requests can replace the stored result.
import { expect } from 'bun:test';
import { parseCellRef, type CellInput } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import type { CalculatedValue, ErrorValue, Unsupported } from '../../formula/formula-values';
import { ledgerOf, writerOf } from '../../workbook-results/__tests__/results-fixtures';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { GraphBudget } from '../budget';
import type { CalculationScope } from '../request/types';
import { validateCalculationRequest } from '../request/validate';
import type { WriterRegion } from '../writer-functions';
import { WriterCalculation } from '../writer';

export { c, row };
export { errorValue as error } from '../../formula/formula-values';

const sentinel = 987654;
export const f = (address: string, formula: string) => c(address, sentinel, { f: formula });
export const manual = (sheets: readonly FixtureSheet[], date1904 = false) =>
  buildXlsx({
    date1904,
    calcPr: 'calcMode="manual" fullCalcOnLoad="1" calcCompleted="0"',
    sheets,
  });

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}

export type Expected = number | boolean | string | ErrorValue;
export function expected(value: Expected): CalculatedValue {
  if (typeof value === 'number') return { kind: 'number', value };
  if (typeof value === 'boolean') return { kind: 'boolean', value };
  if (typeof value === 'string') return { kind: 'string', text: value };
  return value;
}

export function session(
  bytes: Uint8Array,
  region?: WriterRegion,
  sessionTime = Date.UTC(2025, 0, 1)
) {
  const writer = writerOf(bytes);
  const ledger = ledgerOf(writer);
  const calculation = new WriterCalculation(writer, ledger, region);
  let sequence = 0;
  function run(
    scope: CalculationScope = { kind: 'workbook' },
    budget = new GraphBudget(),
    utcMillis = sessionTime,
    seed?: number
  ) {
    const checked = validateCalculationRequest({
      revision: writer.revision,
      job: 'explicit',
      mode: 'manual',
      scope,
    });
    if (!checked.ok) throw Error(checked.code);
    const result = finish(calculation.run(checked.request, budget, utcMillis, seed));
    if (!result.ok) throw Error(result.code);
    expect(result.result.snapshot).toBe(live());
    expect(ledger.published()).toBe(result.result);
    return result;
  }

  function change(operation: 'undo' | 'redo' | { sheet: string; ref: string; value: CellInput }) {
    const baseRevision = writer.revision;
    const prepared = writer.prepare(
      typeof operation === 'string'
        ? { kind: operation, baseRevision }
        : {
            kind: 'edit',
            baseRevision,
            ops: [{ op: 'setCellValue', ...operation }],
            selectionBefore: null,
            selectionAfter: null,
          }
    );
    if (!prepared.ok) throw Error(prepared.storeCode ?? prepared.code);
    const committed = writer.commit(prepared.ticket, { sequence: ++sequence });
    if (!committed.ok) throw Error(committed.fault);
    expect(writer.counters().listenerErrors).toBe(0);
  }

  const live = () => writer.view()!.snapshot!;
  return {
    ledger,
    live,
    run,
    edit: (ref: string, value: CellInput, sheet = 'Inputs') => change({ sheet, ref, value }),
    undo: () => change('undo'),
    redo: () => change('redo'),
    read(ref = 'A1', sheet = 'Result') {
      const { row, col } = parseCellRef(ref)!;
      const cell = ledger.cell(sheet, row, col);
      if (cell.state === 'current') return cell.value;
      if (cell.state === 'unsupported') return cell.result;
      throw Error(sheet + '!' + ref + ' is ' + cell.state);
    },
    stored(ref = 'A1', sheet = 'Result') {
      const { row, col } = parseCellRef(ref)!;
      return snapshotCellSource(live())!.cell(sheet, row, col);
    },
    save(kind: 'plain' | 'stale-save' = 'plain') {
      const saved = saveWorkbookCopy(writer, ledger, { kind, unattended: false });
      if (!saved.ok) throw Error(JSON.stringify(saved));
      return saved;
    },
    dispose: () => calculation.dispose(),
  };
}

function records(): FixtureSheet[] {
  return [
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 'Code'), c('B1', 'Qty'), c('C1', 'Weight')]) +
        row(2, [c('A2', 'Al'), c('B2', -2), c('C2', 5), c('E2', 'Al')]) +
        row(3, [c('A3', 'Alpha'), c('B3', 0), c('C3', 7), c('D3', '')]) +
        row(4, [c('A4', 'Al*'), c('B4', 2), c('C4', 9), c('D4', false), c('H4', '=Al~~')]) +
        row(5, [c('A5', 'Al?'), c('B5', 4), c('C5', 11), c('D5', true)]) +
        row(6, [c('A6', 'Al~'), c('B6', 6), c('C6', 13), c('D6', '#N/A', { t: 'e' })]) +
        row(7, [c('A7', 'Beta'), c('B7', 8), c('C7', 15), c('D7', '003')]),
    },
    {
      name: 'Rates',
      rows:
        row(1, [c('A1', -8), c('B1', -2), c('C1', 0), c('D1', 6), c('E1', 9)]) +
        row(2, [c('A2', 'sx'), c('B2', 'sy'), c('C2', 'sz'), c('D2', 'qt'), c('E2', 'pi')]) +
        row(3, [c('A3', 2), c('B3', 3), c('C3', 5), c('D3', 7), c('E3', 11)]) +
        row(4, [
          c('A4', false),
          c('B4', true),
          c('D4', '#VALUE!', { t: 'e' }),
          c('E4', '#N/A', { t: 'e' }),
        ]) +
        row(5, [
          c('A5', 'tag*'),
          c('B5', 'tag?'),
          c('C5', 'TAG~'),
          c('D5', 'tag'),
          c('E5', 'tag'),
        ]) +
        row(6, [c('A6', 13), c('B6', 17), c('C6', 19), c('D6', 23), c('E6', 29)]),
    },
  ];
}

export const workbook = (
  formula: string,
  data: readonly FixtureSheet[] = records(),
  date1904 = false
) => manual([...data, { name: 'Result', rows: row(1, [f('A1', formula)]) }], date1904);

export function check(
  formula: string,
  value: Expected,
  data?: readonly FixtureSheet[],
  tolerance = 0,
  region?: WriterRegion,
  date1904 = false,
  utcMillis?: number
) {
  const book = session(workbook(formula, data, date1904), region, utcMillis);
  const target = expected(value);
  expect(book.stored()).toMatchObject({
    kind: 'formula',
    text: formula,
    stored: expected(sentinel),
  });
  expect(book.ledger.published()).toBeNull();
  expect(book.run().diagnostic).toBeNull();
  const answer = book.read();
  if (tolerance > 0 && answer.kind === 'number' && target.kind === 'number') {
    expect(Math.abs(answer.value - target.value)).toBeLessThanOrEqual(tolerance);
  } else expect(answer).toEqual(target);
  // The stored cache and the rebuilt value must match the calculated value exactly.
  const saved = book.save();
  expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
  expect(saved.written).toBeGreaterThan(0);
  const reopened = session(saved.bytes, region, utcMillis);
  expect(reopened.ledger.published()).toBeNull();
  expect(reopened.stored()).toMatchObject({ kind: 'formula', text: formula, stored: answer });
  expect(reopened.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
  expect(reopened.run({ kind: 'rebuild' }).diagnostic).toBeNull();
  expect(reopened.read()).toEqual(answer);
  book.dispose();
  reopened.dispose();
}

export function refuse(
  formula: string,
  reason: Unsupported['reason'],
  data?: readonly FixtureSheet[],
  region?: WriterRegion,
  date1904 = false
) {
  const book = session(workbook(formula, data, date1904), region);
  expect(book.run().result.complete).toBe(false);
  expect(book.read()).toMatchObject({ kind: 'unsupported', reason });
  const saved = book.save();
  expect(saved.incomplete).toBe(true);
  const reopened = session(saved.bytes, region);
  expect(reopened.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
  expect(reopened.stored()).toMatchObject({
    kind: 'formula',
    text: formula,
    stored: expected(sentinel),
  });
  book.dispose();
  reopened.dispose();
}
