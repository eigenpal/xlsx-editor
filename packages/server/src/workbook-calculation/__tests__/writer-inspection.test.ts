/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// x:sheet (CT_Sheet, 18.2.19), x:sheets (CT_Sheets, 18.2.20),
// x:f (CT_CellFormula, 18.3.1.40) and x:v (ST_Xstring, 18.3.1.96).
import { test } from 'bun:test';
import { check, row, f, error } from './writer-functions';

test('The ISFORMULA function detects its own formula without a value cycle', () => {
  check('_xlfn.ISFORMULA(A1)', true);
});

test('The ISFORMULA function rejects a missing cell as a formula', () => {
  check('_xlfn.ISFORMULA(XFD1048576)', false);
});

test('The ISFORMULA function identifies formulas that return errors', () => {
  check('_xlfn.ISFORMULA(Inputs!A1)', true, [{ name: 'Inputs', rows: row(1, [f('A1', '1/0')]) }]);
});

test('The ISFORMULA function requires a reference', () => {
  check('_xlfn.ISFORMULA("C1")', error('#VALUE!'));
});

test('The FORMULATEXT function reads the edit text of its own cell', () => {
  check('_xlfn.FORMULATEXT(A1)', '=FORMULATEXT(A1)');
});

test('The FORMULATEXT function uses the upper left of a range', () => {
  check('_xlfn.FORMULATEXT(Inputs!A1:D5)', '=1+2', [
    { name: 'Inputs', rows: row(1, [f('A1', '1+2'), f('B1', '3+4')]) },
  ]);
});

test('The FORMULATEXT function keeps quoted names and shows the editable spelling', () => {
  check('_xlfn.FORMULATEXT(Inputs!A1)', '=LET(net,1,net&"_xlfn.SUM")', [
    { name: 'Inputs', rows: row(1, [f('A1', '_xlfn.LET(_xlpm.net,1,_xlpm.net&"_xlfn.SUM")')]) },
  ]);
});

test('The FORMULATEXT function returns the missing value error for an empty cell', () => {
  check('_xlfn.FORMULATEXT(B1)', error('#N/A'));
});

test('The FORMULATEXT function refuses a number as a cell address', () => {
  check('_xlfn.FORMULATEXT(3)', error('#VALUE!'));
});

test('The SHEET function counts from one using the formula location', () => {
  check('_xlfn.SHEET()', 3);
});

test('The SHEET function accepts a sheet name with different case', () => {
  check('_xlfn.SHEET("rATes")', 2);
});

test('The SHEET function identifies a sheet from a column reference', () => {
  check('_xlfn.SHEET(Inputs!A:A)', 1);
});

test('The SHEET function finds a very hidden sheet by name', () => {
  check('_xlfn.SHEET("Next")', 2, [
    { name: 'First', rows: '' },
    { name: 'Next', rows: '', state: 'veryHidden' },
  ]);
});

test('The SHEET function reports an absent name', () => {
  check('_xlfn.SHEET("No such sheet")', error('#N/A'));
});

test('The SHEETS function includes hidden sheets in the workbook count', () => {
  check('_xlfn.SHEETS()', 3, [
    { name: 'First', state: 'hidden', rows: '' },
    { name: 'Next', rows: '', state: 'veryHidden' },
  ]);
});

test('The SHEETS function counts a single sheet for a block', () => {
  check('_xlfn.SHEETS(Rates!A1:B12)', 1);
});

test('The SHEETS function requires a reference when an argument is present', () => {
  check('_xlfn.SHEETS(3)', error('#REF!'));
});
