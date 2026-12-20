/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Small trusted synthetic workbooks for the snapshot tests (server task 2.2).
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { captureSnapshot, openWorkbookSnapshot } from '../snapshot';
import type { WorkbookDocumentStore } from '@xlsx-editor.dev/core/store';

/**
 * `Calc`: A1 = 2, B1 = A1*2 with an imported cache 999 (wrong), C1 = B1+1 with cache 1000, and
 * D1 = A1+1 with no cache. `Other`: text, a logical, an error, and a date.
 */
export function quantityBook(calcPr?: string): Uint8Array {
  return buildXlsx({
    ...(calcPr ? { calcPr } : {}),
    sheets: [
      {
        name: 'Calc',
        rows: row(1, [
          c('A1', 2),
          '<c r="B1"><f>A1*2</f><v>999</v></c>',
          '<c r="C1"><f>B1+1</f><v>1000</v></c>',
          '<c r="D1"><f>A1+1</f></c>',
        ]),
      },
      {
        name: 'Other',
        rows:
          row(1, [
            c('A1', 'text', { t: 'str' }),
            c('B1', true),
            c('C1', '#N/A', { t: 'e' }),
            c('D1', '2024-01-02T00:00:00', { t: 'd' }),
          ]) + row(2, [c('A2', 1.5)]),
      },
    ],
  });
}

/** A sheet of `rows` rows with values in columns A, C, and E. */
export function gridBook(rows: number): Uint8Array {
  let body = '';
  for (let r = 1; r <= rows; r += 1)
    body += row(r, [c(`A${r}`, r), c(`C${r}`, r * 10), c(`E${r}`, r * 100)]);
  return buildXlsx({ sheets: [{ name: 'Grid', rows: body }] });
}

/** A snapshot of a store that must capture. */
export function capture(store: WorkbookDocumentStore) {
  const captured = captureSnapshot(store);
  if (!captured.ok) throw new Error(`capture: ${captured.refusal}`);
  return captured.snapshot;
}

/** Open bytes that must open. */
export function open(bytes: Uint8Array) {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw new Error(`open: ${opened.refusal}`);
  return opened;
}
