/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The runner of the measured case tables: one test per function name, each case at its own cell.
import { describe, expect, test } from 'bun:test';
import { cellAt, value } from './eval';

/** The relative tolerance of a measured number, which has 15 significant digits. */
const TOLERANCE = 1e-9;

/** Run the cases of a table: lines of cell, formula and result, separated by tabs. */
export function measuredSuite(system: string, date1904: boolean, table: string) {
  const groups = new Map<string, [string, string, string][]>();
  for (const line of table.split('\n')) {
    if (line === '') continue;
    const [cell, formula, want] = line.split('\t') as [string, string, string];
    const name = /^[A-Z.]+/.exec(formula)![0];
    const list = groups.get(name) ?? [];
    list.push([cell, formula, want]);
    groups.set(name, list);
  }
  describe(`measured cases, ${system} date system`, () => {
    for (const [name, cases] of groups)
      test(`${name}: ${cases.length} cases`, () => {
        for (const [cell, formula, want] of cases) {
          const got = value(formula, { at: cellAt(cell), date1904 });
          if (want.startsWith('#')) {
            expect(`${cell} ${formula} ${got}`).toBe(`${cell} ${formula} ${want}`);
            continue;
          }
          const expected = Number(want);
          const error = Math.abs(Number(got) - expected) / Math.max(1, Math.abs(expected));
          expect({ cell, formula, close: error <= TOLERANCE }).toEqual({
            cell,
            formula,
            close: true,
          });
        }
      });
  });
}
