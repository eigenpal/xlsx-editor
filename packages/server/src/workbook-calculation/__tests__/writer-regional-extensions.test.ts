/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, row, check, error } from './writer-functions';
import { pointRegion } from './regional-inputs';
const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 1), c('B1', 2), c('C1', 4), c('D1', 'aa'), c('E1', 36528), c('F1', 1)]) +
      row(2, [c('A2', 2), c('B2', 4), c('C2', 2), c('D2', 'ab'), c('E2', 36544), c('F2', 0)]) +
      row(3, [c('A3', 3), c('B3', 6), c('C3', 1), c('D3', 'ba'), c('F3', 1)]) +
      row(4, [c('A4', 4), c('B4', 8), c('C4', 3), c('D4', 'bb'), c('F4', 0)]),
  },
];

test('The DAYS function saves the prefixed formula and result', () => {
  check('_xlfn.DAYS(Inputs!E2,Inputs!E1)', 16, data);
});

test('The ISOWEEKNUM function saves the prefixed formula and result', () => {
  check('_xlfn.ISOWEEKNUM(Inputs!E2)', 3, data);
});

test('The CONCAT function saves the prefixed formula and result', () => {
  check('_xlfn.CONCAT(Inputs!D1:D2,"-",Inputs!A2)', 'aaab-2', data);
});

test('The TEXTJOIN function saves the prefixed formula and result', () => {
  check('_xlfn.TEXTJOIN("/",TRUE,Inputs!D1:D2,Inputs!A2)', 'aa/ab/2', data);
});

test('The TEXTBEFORE function saves the prefixed formula and result', () => {
  check('_xlfn.TEXTBEFORE("rim|hub|bolt","|",-1)', 'rim|hub', data);
});

test('The TEXTAFTER function saves the prefixed formula and result', () => {
  check('_xlfn.TEXTAFTER("rim|hub|bolt","|",2)', 'bolt', data);
});

test('The TEXTSPLIT function saves the prefixed formula and result', () => {
  check('INDEX(_xlfn.TEXTSPLIT("rim,hub;bolt,nut",",",";"),2,1)', 'bolt', data);
});

test('The UNICHAR function saves the prefixed formula and result', () => {
  check('_xlfn.UNICHAR(119070)', '𝄞', data);
});

test('The UNICODE function saves the prefixed formula and result', () => {
  check('_xlfn.UNICODE("\ud834\udd1e clef")', 119070, data);
});

test('The VALUETOTEXT function saves the prefixed formula and result', () => {
  check('_xlfn.VALUETOTEXT("a""b",1)', '"a""b"', data);
});

test('The ARRAYTOTEXT function saves the prefixed formula and result with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT(Inputs!A1:B2,1)', '{1,2;2,4}', data, 0, pointRegion);
});

test('The NUMBERVALUE function saves the prefixed formula and result', () => {
  check('_xlfn.NUMBERVALUE("1.234,75",",",".")', 1234.75, data);
});

test('The DAYS function calculates a boundary value in case 1', () => {
  check('_xlfn.DAYS(Inputs!E1,Inputs!E2)', -16, data);
});

test('The DAYS function calculates a boundary value in case 2', () => {
  check('_xlfn.DAYS(Inputs!E1+0.9,Inputs!E1)', 0, data);
});

test('The ISOWEEKNUM function calculates a boundary value in case 1', () => {
  check('_xlfn.ISOWEEKNUM(Inputs!E1)', 1, data);
});

test('The CONCAT function reads an array or range in case 1', () => {
  check('_xlfn.CONCAT(Inputs!D1:D6)', 'aaabbabb', data);
});

test('The TEXTJOIN function reads an array or range in case 1', () => {
  check('_xlfn.TEXTJOIN("|",FALSE,Inputs!D3:D6)', 'ba|bb||', data);
});

test('The TEXTJOIN function reads an array or range in case 2', () => {
  check('_xlfn.TEXTJOIN("|",TRUE,Inputs!D3:D6)', 'ba|bb', data);
});

test('The TEXTBEFORE function calculates a boundary value in case 1', () => {
  check('_xlfn.TEXTBEFORE("HUB|bolt","b",1,1)', 'HU', data);
});

test('The TEXTAFTER function calculates a boundary value in case 1', () => {
  check('_xlfn.TEXTAFTER("HUB|bolt","b",1,1)', '|bolt', data);
});

test('The TEXTBEFORE function calculates a boundary value in case 2', () => {
  check('_xlfn.TEXTBEFORE("aa:bb",":",1,0,0,MISSING(3))', 'aa', data);
});

test('The TEXTAFTER function calculates a boundary value in case 2', () => {
  check('_xlfn.TEXTAFTER("aa:bb","!",1,0,0,"absent")', 'absent', data);
});

test('The TEXTSPLIT function reads an array or range in case 1', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a,,c;d",",",";",TRUE,0,"*"),2,2)', '*', data);
});

test('The TEXTSPLIT function reads an array or range in case 2', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a,,c;d",",",";",FALSE),1,2)', '', data);
});

test('The TEXTSPLIT function reports an invalid input in case 1', () => {
  check('INDEX(_xlfn.TEXTSPLIT("a,b;c",",",";"),2,2)', error('#N/A'), data);
});

test('The TEXTBEFORE function reports an invalid input in case 1', () => {
  check('_xlfn.TEXTBEFORE("abc","!")', error('#N/A'), data);
});

test('The TEXTAFTER function reports an invalid input in case 1', () => {
  check('_xlfn.TEXTAFTER("abc","-",0)', error('#VALUE!'), data);
});

test('The UNICHAR function reports an invalid input in case 1', () => {
  check('_xlfn.UNICHAR(0)', error('#VALUE!'), data);
});

test('The UNICODE function reports an invalid input in case 1', () => {
  check('_xlfn.UNICODE("")', error('#VALUE!'), data);
});

test('The UNICHAR function calculates a boundary value in case 1', () => {
  check('_xlfn.UNICHAR(8364)', '€', data);
});

test('The UNICODE function calculates a boundary value in case 1', () => {
  check('_xlfn.UNICODE("\u00e9clair")', 233, data);
});

test('The VALUETOTEXT function calculates a boundary value in case 1', () => {
  check('_xlfn.VALUETOTEXT("a""b")', 'a"b', data);
});

test('The ARRAYTOTEXT function calculates a boundary value in case 1 with a supplied region', () => {
  check('_xlfn.ARRAYTOTEXT(Inputs!A1:B2)', '1, 2, 2, 4', data, 0, pointRegion);
});

test('The NUMBERVALUE function calculates a boundary value in case 1 with a supplied region', () => {
  check('_xlfn.NUMBERVALUE("1,234.5")', 1234.5, data, 0, pointRegion);
});

test('The NUMBERVALUE function calculates a boundary value in case 2', () => {
  check('_xlfn.NUMBERVALUE("25%%")', 0.0025, data);
});

test('The NUMBERVALUE function reports an invalid input in case 1', () => {
  check('_xlfn.NUMBERVALUE("abc")', error('#VALUE!'), data);
});

test('The TEXTSPLIT function reads an array or range in case 3', () => {
  check('INDEX(_xlfn.TEXTSPLIT("p/q;r/s","/",";"),1,1)', 'p', data);
});

test('The TEXTSPLIT function reads an array or range in case 4', () => {
  check('INDEX(_xlfn.TEXTSPLIT("p/q;r/s","/",";"),1,2)', 'q', data);
});

test('The TEXTSPLIT function reads an array or range in case 5', () => {
  check('INDEX(_xlfn.TEXTSPLIT("p/q;r/s","/",";"),2,1)', 'r', data);
});

test('The TEXTSPLIT function reads an array or range in case 6', () => {
  check('INDEX(_xlfn.TEXTSPLIT("p/q;r/s","/",";"),2,2)', 's', data);
});
