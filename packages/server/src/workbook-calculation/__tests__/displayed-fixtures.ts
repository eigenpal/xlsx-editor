/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Synthetic workbooks with x:calcPr/@fullPrecision (CT_CalcPr, ECMA-376 Part 1, 18.2.2) and a real
// writer calculation for the tests of the displayed values.
import {
  buildXlsx,
  c,
  esc,
  type FixtureSheet,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { edit, ledgerOf, writerOf } from '../../workbook-results/__tests__/results-fixtures';
import { GraphBudget } from '../budget';
import type { CalculationScope } from '../request/types';
import { validateCalculationRequest } from '../request/validate';
import { WriterCalculation } from '../writer';

export function finish<T>(job: Generator<void, T>) {
  let x = job.next();
  while (!x.done) x = job.next();
  return x.value;
}
export interface Extra {
  readonly dxfs?: readonly string[];
  readonly styles?: FixtureWorkbook['styles'];
  readonly sheet?: Omit<FixtureSheet, 'name' | 'rows'>;
  readonly others?: readonly FixtureSheet[];
}
/** `s="n"` is the n-th code, from 1. `s="0"` is `General`. */
export function workbook(
  rows: string,
  codes: readonly string[],
  precision = '0',
  extra: Extra = {}
) {
  return buildXlsx({
    calcPr: 'calcMode="manual"' + (precision && ` fullPrecision="${precision}"`),
    styles: {
      numFmts: codes.map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(code)}"/>`),
      cellXfs: codes.map(
        (_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0"/>`
      ),
      ...(extra.dxfs ? { dxfs: extra.dxfs } : {}),
      ...extra.styles,
    },
    sheets: [{ name: 'Inputs', rows, ...extra.sheet }, ...(extra.others ?? [])],
  });
}
export const money = (ref: string, value: number, f?: string) =>
  c(ref, value, { s: 1, ...(f && { f }) });
export function book(bytes: Uint8Array) {
  const writer = writerOf(bytes);
  const ledger = ledgerOf(writer);
  const engine = new WriterCalculation(writer, ledger);
  return {
    writer,
    ledger,
    set: (ref: string, value: number) => edit(writer, ref, { type: 'number', value }),
    run(budget = new GraphBudget(), scope: CalculationScope = { kind: 'workbook' }) {
      const checked = validateCalculationRequest({
        scope,
        revision: writer.revision,
        job: 'explicit',
        mode: 'manual',
      });
      if (!checked.ok) throw Error(checked.code);
      return finish(engine.run(checked.request, budget, Date.UTC(2025, 0, 1)));
    },
    value: (col: number) => ledger.cell('Inputs', 0, col),
  };
}
export const current = (value: number) => ({ state: 'current', value: { kind: 'number', value } });
export const REFUSED = { ok: false, code: 'precision-unverified' } as const;
