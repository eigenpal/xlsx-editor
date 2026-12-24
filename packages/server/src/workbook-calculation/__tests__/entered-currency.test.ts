/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.3.1.40 (x:f, CT_CellFormula).
import { test } from 'bun:test';
import { checkEntered } from './check-entered';

test('entered conversions survive undo, redo, save and a full rebuild', () => {
  for (const [formula, expected] of [
    ['EUROCONVERT(Inputs!B6,"EUR","ITL")', 11618],
    ['EUROCONVERT(1,"FRF","DEM",,3)', 0.3],
    ['EUROCONVERT(1,"FRF","DEM",TRUE,3)', 0.152 * 1.95583],
  ] as const)
    checkEntered(formula, formula, expected);
});
