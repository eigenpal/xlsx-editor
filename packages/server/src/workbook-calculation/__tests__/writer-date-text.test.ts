/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check as calculate, error } from './regional-inputs';
import type { Expected } from './writer-functions';
function check(formula: string, value: Expected, tolerance = 0) {
  calculate(formula, value, {}, tolerance);
}
function checkRegion(formula: string, value: Expected) {
  calculate(formula, value, { locale: 'point' });
}
function check1904(formula: string, value: Expected, tolerance = 0) {
  calculate(formula, value, { date1904: true }, tolerance);
}

// ECMA-376 Part 1, 18.17.7.11.
test('The ASC function saves its result after manual calculation', () => {
  check('ASC("Ａ")', 'A');
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function saves its result after manual calculation', () => {
  check('CHAR(65)', 'A');
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function saves its result after manual calculation', () => {
  check('CLEAN("ab")', 'ab');
});

// ECMA-376 Part 1, 18.17.7.41.
test('The CODE function saves its result after manual calculation', () => {
  check('CODE("A")', 65);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function saves its result after manual calculation', () => {
  check('DATE(2000,1,3)', 36528);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function saves its result after manual calculation', () => {
  check('DATEDIF(36528,36532,"D")', 4);
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function saves its result after manual calculation', () => {
  check('DATEVALUE("2000-01-03")', 36528);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function saves its result after manual calculation', () => {
  check('DAY(36528)', 3);
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function saves its result after manual calculation', () => {
  check('DAYS360(36528,36559)', 30);
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function saves its result after manual calculation with a supplied region', () => {
  checkRegion('DOLLAR(12,2)', '$12.00');
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function saves its result after manual calculation', () => {
  check('EDATE(36528,1)', 36559);
});

// ECMA-376 Part 1, 18.17.7.107.
test('The EOMONTH function saves its result after manual calculation', () => {
  check('EOMONTH(36528,0)', 36556);
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function saves its result after manual calculation', () => {
  check('EXACT("a","A")', false);
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function saves its result after manual calculation', () => {
  check('FIND("b","abc")', 2);
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function saves its result after manual calculation', () => {
  check('FINDB("b","abc",1)', 2);
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function saves its result after manual calculation', () => {
  check('FIXED(12,2)', '12.00');
});

// ECMA-376 Part 1, 18.17.7.144.
test('The HOUR function saves its result after manual calculation', () => {
  check('HOUR(0.5)', 12);
});

// ECMA-376 Part 1, 18.17.7.187.
test('The JIS function saves its result after manual calculation', () => {
  check('JIS("A")', 'Ａ');
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function saves its result after manual calculation', () => {
  check('LEFTB("abc",1)', 'a');
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function saves its result after manual calculation', () => {
  check('LENB("abc")', 3);
});

// ECMA-376 Part 1, 18.17.7.211.
test('The MIDB function saves its result after manual calculation', () => {
  check('MIDB("abc",2,1)', 'b');
});

// ECMA-376 Part 1, 18.17.7.214.
test('The MINUTE function saves its result after manual calculation', () => {
  check('MINUTE(0.125)', 0);
});

// ECMA-376 Part 1, 18.17.7.220.
test('The MONTH function saves its result after manual calculation', () => {
  check('MONTH(36528)', 1);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function saves its result after manual calculation', () => {
  check('NETWORKDAYS(36528,36532)', 5);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function saves its result after manual calculation', () => {
  check('NETWORKDAYS.INTL(36528,36532,1)', 5);
});

// ECMA-376 Part 1, 18.17.7.262.
test('The PROPER function saves its result after manual calculation', () => {
  check('PROPER("red ball")', 'Red Ball');
});

// ECMA-376 Part 1, 18.17.7.272.
test('The REPLACE function saves its result after manual calculation', () => {
  check('REPLACE("abc",2,1,"d")', 'adc');
});

// ECMA-376 Part 1, 18.17.7.273.
test('The REPLACEB function saves its result after manual calculation', () => {
  check('REPLACEB("abc",2,1,"d")', 'adc');
});

// ECMA-376 Part 1, 18.17.7.274.
test('The REPT function saves its result after manual calculation', () => {
  check('REPT("a",2)', 'aa');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function saves its result after manual calculation', () => {
  check('RIGHTB("abc",1)', 'c');
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function saves its result after manual calculation', () => {
  check('SEARCH("B","abc")', 2);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function saves its result after manual calculation', () => {
  check('SEARCHB("B","abc")', 2);
});

// ECMA-376 Part 1, 18.17.7.287.
test('The SECOND function saves its result after manual calculation', () => {
  check('SECOND(0.5)', 0);
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function saves its result after manual calculation', () => {
  check('SUBSTITUTE("abc","b","d")', 'adc');
});

// ECMA-376 Part 1, 18.17.7.315.
test('The T function saves its result after manual calculation', () => {
  check('T("sample")', 'sample');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function saves its result after manual calculation with a supplied region', () => {
  checkRegion('TEXT(12,"0.00")', '12.00');
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function saves its result after manual calculation', () => {
  check('TIME(6,0,0)', 0.25);
});

// ECMA-376 Part 1, 18.17.7.324.
test('The TIMEVALUE function saves its result after manual calculation', () => {
  check('TIMEVALUE("12:00")', 0.5);
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function saves its result after manual calculation', () => {
  check('USDOLLAR(12,2)', '$12.00');
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function saves its result after manual calculation with a supplied region', () => {
  checkRegion('VALUE("12.5")', 12.5);
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function saves its result after manual calculation', () => {
  check('WEEKDAY(36528,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function saves its result after manual calculation', () => {
  check('WEEKNUM(36528,2)', 2);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function saves its result after manual calculation', () => {
  check('WORKDAY(36528,4)', 36532);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function saves its result after manual calculation', () => {
  check('WORKDAY.INTL(36528,4,1)', 36532);
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function saves its result after manual calculation', () => {
  check('YEAR(36528)', 2000);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function saves its result after manual calculation', () => {
  check('YEARFRAC(36528,36559,0)', 1 / 12, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.41.
test('The CODE function reports an out-of-domain argument', () => {
  check('CODE("")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function reports an out-of-domain argument', () => {
  check('DATEDIF(36531,36528,"D")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function reports an out-of-domain argument', () => {
  check('FIND("b","AB")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function reports an out-of-domain argument', () => {
  check('FINDB("b","AB",1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function reports an out-of-domain argument', () => {
  check('LEFTB("abc",-1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.211.
test('The MIDB function reports an out-of-domain argument', () => {
  check('MIDB("abc",0,1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.272.
test('The REPLACE function reports an out-of-domain argument', () => {
  check('REPLACE("abc",0,1,"d")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.273.
test('The REPLACEB function reports an out-of-domain argument', () => {
  check('REPLACEB("abc",0,1,"d")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.274.
test('The REPT function reports an out-of-domain argument', () => {
  check('REPT("a",-1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function reports an out-of-domain argument', () => {
  check('RIGHTB("abc",-1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function reports an out-of-domain argument', () => {
  check('SEARCH("X","abc")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function reports an out-of-domain argument', () => {
  check('SEARCHB("X","abc")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function reports an out-of-domain argument', () => {
  check('SUBSTITUTE("aba","a","c",0)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function reports an out-of-domain argument', () => {
  check('YEARFRAC(36528,36559,5)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function handles the stated endpoint', () => {
  check('EXACT("","")', true);
});

// ECMA-376 Part 1, 18.17.7.11.
test('The ASC function keeps the explicit text and regional settings', () => {
  check('ASC("abc")', 'abc');
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function keeps the explicit text and regional settings', () => {
  check('CHAR(90)', 'Z');
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function keeps the explicit text and regional settings', () => {
  check('CLEAN("a"&CHAR(9)&"b")', 'ab');
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function keeps the explicit text and regional settings with a supplied region', () => {
  checkRegion('DOLLAR(1234.5,2)', '$1,234.50');
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function keeps the explicit text and regional settings', () => {
  check('FIXED(1234.5,2,TRUE)', '1234.50');
});

// ECMA-376 Part 1, 18.17.7.187.
test('The JIS function keeps the explicit text and regional settings', () => {
  check('JIS("Ａ")', 'Ａ');
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function keeps the explicit text and regional settings', () => {
  check('LENB("")', 0);
});

// ECMA-376 Part 1, 18.17.7.262.
test('The PROPER function keeps the explicit text and regional settings', () => {
  check('PROPER("red-ball")', 'Red-Ball');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the explicit text and regional settings with a supplied region', () => {
  checkRegion('TEXT(1234.5,"0.0")', '1234.5');
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function keeps the explicit text and regional settings', () => {
  check('USDOLLAR(1234.5,2)', '$1,234.50');
});

// ECMA-376 Part 1, 18.17.7.315.
test('The T function discards a number in text context', () => {
  check('T(1)', '');
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function uses explicit decimal and grouping symbols with a supplied region', () => {
  checkRegion('VALUE("1,234.5")', 1234.5);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function uses the 1904 calendar fixture', () => {
  check1904('DATE(2000,1,3)', 35066);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function uses the 1904 calendar fixture', () => {
  check1904('DATEDIF(35066,35070,"D")', 4);
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function uses the 1904 calendar fixture', () => {
  check1904('DATEVALUE("2000-01-03")', 35066);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function uses the 1904 calendar fixture', () => {
  check1904('DAY(35066)', 3);
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function uses the 1904 calendar fixture', () => {
  check1904('DAYS360(35066,35097)', 30);
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function uses the 1904 calendar fixture', () => {
  check1904('EDATE(35066,1)', 35097);
});

// ECMA-376 Part 1, 18.17.7.107.
test('The EOMONTH function uses the 1904 calendar fixture', () => {
  check1904('EOMONTH(35066,0)', 35094);
});

// ECMA-376 Part 1, 18.17.7.144.
test('The HOUR function uses the 1904 calendar fixture', () => {
  check1904('HOUR(0.25)', 6);
});

// ECMA-376 Part 1, 18.17.7.214.
test('The MINUTE function uses the 1904 calendar fixture', () => {
  check1904('MINUTE(0.0625)', 30);
});

// ECMA-376 Part 1, 18.17.7.220.
test('The MONTH function uses the 1904 calendar fixture', () => {
  check1904('MONTH(35066)', 1);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function uses the 1904 calendar fixture', () => {
  check1904('NETWORKDAYS(35066,35070)', 5);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function uses the 1904 calendar fixture', () => {
  check1904('NETWORKDAYS.INTL(35066,35070,"0000011")', 5);
});

// ECMA-376 Part 1, 18.17.7.287.
test('The SECOND function uses the 1904 calendar fixture', () => {
  check1904('SECOND(0.015625)', 30);
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function uses the 1904 calendar fixture', () => {
  check1904('TIME(12,0,0)', 0.5);
});

// ECMA-376 Part 1, 18.17.7.324.
test('The TIMEVALUE function uses the 1904 calendar fixture', () => {
  check1904('TIMEVALUE("06:00")', 0.25);
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function uses the 1904 calendar fixture', () => {
  check1904('WEEKDAY(35066,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function uses the 1904 calendar fixture', () => {
  check1904('WEEKNUM(35066,2)', 2);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function uses the 1904 calendar fixture', () => {
  check1904('WORKDAY(35066,4)', 35070);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function uses the 1904 calendar fixture', () => {
  check1904('WORKDAY.INTL(35066,4,"0000011")', 35070);
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function uses the 1904 calendar fixture', () => {
  check1904('YEAR(35066)', 2000);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function uses the 1904 calendar fixture', () => {
  check1904('YEARFRAC(35066,35097,0)', 1 / 12, 1e-15);
});
