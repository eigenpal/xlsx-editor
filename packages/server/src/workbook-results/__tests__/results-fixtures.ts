/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Small trusted synthetic workbooks and a real writer for the result ledger tests (server task
// 2.4). No evaluator: every result is supplied by the test.
import type { CellInput } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { SessionGeneration } from '../../workbook-command/types';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';
import { createResultLedger, type ResultLedger } from '../ledger';
import type { SuppliedResult } from '../types';

export const SESSION = 'session-1' as SessionGeneration;

/**
 * `Inputs`: A1 = 2, A2 = 3. `Totals`: B1 = SUM(Inputs!A1:A3) with an imported cache 999 (wrong),
 * C1 = B1*2 with cache 1998, D1 = 7*7 with cache 49, E1 = "a"&"b", F1 = 1=1, G1 = 1/0. `Notes`:
 * text only. The validation case 1 of the change, with one formula of each cache type.
 */
export function quantityBook(calcPr?: string): Uint8Array {
  return buildXlsx({
    ...(calcPr ? { calcPr } : {}),
    sheets: [
      { name: 'Inputs', rows: row(1, [c('A1', 2)]) + row(2, [c('A2', 3)]) },
      {
        name: 'Totals',
        rows: row(1, [
          '<c r="B1"><f>SUM(Inputs!A1:A3)</f><v>999</v></c>',
          '<c r="C1"><f>B1*2</f><v>1998</v></c>',
          '<c r="D1"><f>7*7</f><v>49</v></c>',
          '<c r="E1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>',
          '<c r="F1" t="b"><f>1=1</f><v>1</v></c>',
          '<c r="G1" t="e"><f>1/0</f><v>#DIV/0!</v></c>',
        ]),
      },
      { name: 'Notes', rows: row(1, [c('A1', 'note', { t: 'str' })]) },
    ],
  });
}

/** A workbook with no formula. */
export function valuesBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'Inputs', rows: row(1, [c('A1', 2)]) }] });
}

export function writerOf(bytes = quantityBook()): WorkbookWriter {
  const opened = openWriter(bytes, 1);
  if (!opened.ok) throw new Error(opened.refusal);
  return opened.writer;
}

let sequence = 0;

/** Prepare and commit one edit of `Inputs`, as the supervisor does after a durable journal answer. */
export function edit(w: WorkbookWriter, ref: string, value: CellInput): void {
  const p = w.prepare({
    kind: 'edit',
    baseRevision: w.revision,
    ops: [{ op: 'setCellValue', sheet: 'Inputs', ref, value }],
    selectionBefore: null,
    selectionAfter: null,
  });
  if (!p.ok) throw new Error(`${p.code} ${p.storeCode ?? ''}`);
  sequence += 1;
  const done = w.commit(p.ticket, { sequence });
  if (!done.ok) throw new Error(done.fault);
}

/** Undo the last edit and commit it. */
export function undo(w: WorkbookWriter): void {
  const p = w.prepare({ kind: 'undo', baseRevision: w.revision });
  if (!p.ok) throw new Error(p.code);
  sequence += 1;
  const done = w.commit(p.ticket, { sequence });
  if (!done.ok) throw new Error(done.fault);
}

export function ledgerOf(
  w: WorkbookWriter,
  options: { token?: number; generation?: SessionGeneration; maxResults?: number } = {}
): ResultLedger {
  const made = createResultLedger({
    generation: options.generation ?? SESSION,
    writerToken: options.token ?? 1,
    view: w.view()!,
    ...(options.maxResults ? { limits: { maxResults: options.maxResults } } : {}),
  });
  if (!made.ok) throw new Error(made.code);
  return made.ledger;
}

const num = (value: number) => ({ kind: 'number', value }) as const;

/** Supplied results for every formula of `Totals` (row 0): 5, 10, 49, "ab", TRUE, #DIV/0!. */
export function totals(b1 = 5): SuppliedResult[] {
  const at = (col: number, formula: string, result: SuppliedResult['result']) => ({
    sheet: 'Totals',
    row: 0,
    col,
    formula,
    result,
  });
  return [
    at(1, 'SUM(Inputs!A1:A3)', num(b1)),
    at(2, 'B1*2', num(b1 * 2)),
    at(3, '7*7', num(49)),
    at(4, '"a"&"b"', { kind: 'string', text: 'ab' }),
    at(5, '1=1', { kind: 'boolean', value: true }),
    at(6, '1/0', { kind: 'error', code: '#DIV/0!' }),
  ];
}

/** Request, begin, stage `results` and publish: the result must publish. */
export function calculate(ledger: ResultLedger, results: SuppliedResult[] = totals()) {
  const asked = ledger.request();
  if (!asked.ok) throw new Error(asked.code);
  const begun = ledger.begin();
  if (!begun.ok) throw new Error(begun.code);
  const staged = ledger.stage(begun.ticket, results);
  if (!staged.ok) throw new Error(staged.code);
  const done = ledger.publish(begun.ticket);
  if (!done.ok) throw new Error(done.code);
  return done.generation;
}
