/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, reject } from './regional-inputs';

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function saves the final day of February using day zero', () => {
  check('DATE(2024,Inputs!A1,0)', 45351);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts complete months before the anniversary', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,2,28),"M")', 13);
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function saves leap day and discards the time', () => {
  check('DATEVALUE("2024-02-29T18:00:00")', 43889, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function reads leap day from the supplied run time', () => {
  check('DAY(NOW())', 29);
});

test('The DAYS function saves the signed distance to the first of January', () => {
  check('_xlfn.DAYS(Inputs!H1,TODAY())', -59);
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function uses the European rule for an end date on day thirty one', () => {
  check('DAYS360(Inputs!H1,Inputs!H1+30,TRUE)', 29);
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function clips a January month end to leap day', () => {
  check('EDATE(Inputs!H1+30,1)', 43889, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.107.
test('The EOMONTH function returns the end of the month before March', () => {
  check('EOMONTH(DATE(2024,3,7),-1)', 45351);
});

// ECMA-376 Part 1, 18.17.7.144.
test('The HOUR function saves the hour at the end of a negative fractional day', () => {
  check('HOUR(-0.25)', 18, { date1904: true });
});

test('The ISOWEEKNUM function uses the first Monday of the new week year', () => {
  check('_xlfn.ISOWEEKNUM(DATE(2021,1,4))', 1);
});

test('The ISOWEEKNUM function refuses a week assigned to the previous year', () => {
  reject('_xlfn.ISOWEEKNUM(DATE(2021,1,1))', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.214.
test('The MINUTE function saves the minute at the upper serial boundary', () => {
  check('MINUTE(2958465+TIME(23,59,59))', 59);
});

// ECMA-376 Part 1, 18.17.7.220.
test('The MONTH function keeps the last month of a negative serial day', () => {
  check('MONTH(-0.25)', 12, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function excludes a midweek holiday range from both endpoints', () => {
  check('NETWORKDAYS(Inputs!H1,Inputs!H1+6,Inputs!H2:H3)', 3);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function excludes Monday and Tuesday and a separate holiday', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6,"1100000",Inputs!H4)', 4);
});

// ECMA-376 Part 1, 18.17.7.287.
test('The SECOND function saves the last second of the last available day', () => {
  check('SECOND(2957003+TIME(23,59,59))', 59, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function carries minutes and seconds across midnight', () => {
  check('TIME(23,59,61)', 1 / 86400);
});

// ECMA-376 Part 1, 18.17.7.324.
test('The TIMEVALUE function extracts a time from a combined date and time', () => {
  check('TIMEVALUE("2024-02-29T18:00:00")', 0.75);
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function uses zero for Monday when the flag is three', () => {
  check('WEEKDAY(Inputs!H1,3)', 0);
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function saves the last ISO week that belongs to its own year', () => {
  check('WEEKNUM(DATE(2024,12,29),21)', 52);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function skips two consecutive midweek holidays', () => {
  check('WORKDAY(Inputs!H1,3,Inputs!H2:H3)', 45299);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function moves backwards past a one day weekend', () => {
  check('WORKDAY.INTL(Inputs!H1,-1,11)', 43828, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function saves the last year of the 1904 date system', () => {
  check('YEAR(2957003.75)', 9999, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function uses 366 days for a span containing leap day', () => {
  check('YEARFRAC(Inputs!H1,DATE(2024,3,1),1)', 60 / 366);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function normalizes a month beyond December', () => {
  check('DATE(2023,14,29)', 45351);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function accepts the first day of the 1900 system', () => {
  check('DATE(1900,1,1)', 1);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function uses a four year offset for the 1904 base day', () => {
  check('DATE(4,1,1)', 0, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function normalizes a month twelve positions before January', () => {
  check('DATE(2025,-11,1)', 45292);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function maps serial one to the first day in 1900', () => {
  check('DAY(1)', 1);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function accepts serial zero in the 1904 system', () => {
  check('DAY(0)', 1, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function maps the last fraction before the 1904 base to December', () => {
  check('DAY(-0.125)', 31, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.220.
test('The MONTH function reads March after the unresolved historical dates', () => {
  check('MONTH(61)', 3);
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function accepts the lowest 1904 serial', () => {
  check('YEAR(-695055)', 1, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function accepts the last day of the 1900 system', () => {
  check('YEAR(2958465.5)', 9999);
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function uses the previous year for a negative fraction', () => {
  check('YEAR(-0.5)', 1903, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function reads the first date of the 1904 system', () => {
  check('DATEVALUE("0001-01-01")', -695055, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function clips a January date in a nonleap century', () => {
  check('EDATE(DATE(2100,1,31),1)', 73109);
});

// ECMA-376 Part 1, 18.17.7.107.
test('The EOMONTH function accepts the final month without adding a year', () => {
  check('EOMONTH(2957003,0)', 2957003, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.144.
test('The HOUR function reads the final hour of the 1900 system', () => {
  check('HOUR(2958465+TIME(23,59,59))', 23);
});

// ECMA-376 Part 1, 18.17.7.287.
test('The SECOND function keeps a second across the 1904 base day', () => {
  check('SECOND(-1+TIME(23,59,59))', 59, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.214.
test('The MINUTE function extracts minutes from an exact fraction of one day', () => {
  check('MINUTE(Inputs!K2+1/48)', 30);
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function accepts hour 32767 and wraps to seven', () => {
  check('TIME(32767,0,0)', 7 / 24);
});

// ECMA-376 Part 1, 18.17.7.324.
test('The TIMEVALUE function reads a fraction of a second', () => {
  check('TIMEVALUE("00:00:00.500")', 1 / 172800);
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function uses the first Monday of 2021 as ISO week one', () => {
  check('WEEKNUM(DATE(2021,1,4),21)', 1, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function counts Thursday as one in a Thursday week', () => {
  check('WEEKDAY(Inputs!H4,14)', 1);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function counts backwards through two holidays', () => {
  check('WORKDAY(Inputs!H4,-1,Inputs!H2:H3)', 45292);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function reverses the sign for a reversed week', () => {
  check('NETWORKDAYS(Inputs!H1+6,Inputs!H1,Inputs!H2:H3)', -3);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function returns zero for an entirely excluded week', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6,"1111111")', 0);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function counts Saturday in a Friday only weekend', () => {
  check('WORKDAY.INTL(Inputs!H4,1,16)', 45297);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts Y across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"Y")', 1);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts M across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"M")', 14);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts D across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"D")', 428);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts MD across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"MD")', 3);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts YM across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"YM")', 2);
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function counts YD across February of a leap year', () => {
  check('DATEDIF(Inputs!H1,DATE(2025,3,4),"YD")', 62);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function counts two calendar months with basis 0', () => {
  check('YEARFRAC(Inputs!H1,DATE(2024,3,1),0)', 60 / 360);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function counts two calendar months with basis 2', () => {
  check('YEARFRAC(Inputs!H1,DATE(2024,3,1),2)', 60 / 360);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function counts two calendar months with basis 3', () => {
  check('YEARFRAC(Inputs!H1,DATE(2024,3,1),3)', 60 / 365);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function counts two calendar months with basis 4', () => {
  check('YEARFRAC(Inputs!H1,DATE(2024,3,1),4)', 60 / 360);
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function advances an end date on day thirty one by default', () => {
  check('DAYS360(Inputs!H1,Inputs!H1+30)', 30);
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function uses the default method for an empty method flag', () => {
  check('DAYS360(Inputs!H1,Inputs!H1+30,)', 30);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function includes both endpoints without holidays', () => {
  check('NETWORKDAYS(Inputs!H1,Inputs!H4)', 4);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function uses no holidays for an empty holiday argument', () => {
  check('NETWORKDAYS(Inputs!H1,Inputs!H4,)', 4);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function excludes Saturday and Sunday by default', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6)', 5);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function retains a holiday after an empty weekend', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6,,Inputs!H2)', 4);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function uses a weekend number without holidays', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6,11)', 6);
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function accepts a written empty holiday list with a mask', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!H1+6,"1000000",)', 6);
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function numbers Monday as two when the flag is absent', () => {
  check('WEEKDAY(Inputs!H1)', 2);
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function refuses a written empty week flag', () => {
  reject('WEEKDAY(Inputs!H1,)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function begins the next week on Sunday by default', () => {
  check('WEEKNUM(Inputs!H1+6)', 2);
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function refuses a written empty week flag', () => {
  reject('WEEKNUM(Inputs!H1+6,)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function skips the weekend without a holiday list', () => {
  check('WORKDAY(Inputs!H1,5)', 45299);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function retains the weekend rule with an empty holiday list', () => {
  check('WORKDAY(Inputs!H1,5,)', 45299);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function uses a two day weekend by default', () => {
  check('WORKDAY.INTL(Inputs!H1,-1)', 45289);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function reads a holiday following an empty weekend', () => {
  check('WORKDAY.INTL(Inputs!H1,1,,Inputs!H2)', 45294);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function moves into Saturday with only Sunday excluded', () => {
  check('WORKDAY.INTL(Inputs!H1,5,11)', 45297);
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function moves into Saturday with an empty holiday list', () => {
  check('WORKDAY.INTL(Inputs!H1,5,11,)', 45297);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function uses a thirty day month by default', () => {
  check('YEARFRAC(Inputs!H1,Inputs!H1+31)', 1 / 12);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function uses a thirty day month for an empty basis', () => {
  check('YEARFRAC(Inputs!H1,Inputs!H1+31,)', 1 / 12);
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function uses a digit string as the day of the month', () => {
  check('DATE(2024,1,Inputs!D1)', 45298);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function reads an absent date as zero in the 1904 system', () => {
  check('DAY(Inputs!U1)', 1, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function uses a logical cell to select the European method', () => {
  check('DAYS360(Inputs!H1,Inputs!H1+30,Inputs!F1)', 29);
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function uses false for the minute and an absent second', () => {
  check('TIME(Inputs!D1,Inputs!F2,Inputs!U1)', 7 / 24);
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function uses false as a zero month offset', () => {
  check('EDATE(Inputs!H1,Inputs!F2)', 45292);
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function truncates the supplied basis before selection', () => {
  check('YEARFRAC(Inputs!H1,Inputs!H4,3.75)', 3 / 365);
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function counts duplicate holidays once', () => {
  check('NETWORKDAYS(Inputs!H1,Inputs!H4,{45293,45293,45292})', 2);
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function discards duplicate and weekend holiday positions', () => {
  check('WORKDAY(Inputs!H1,4,{45293,45293,45297})', 45299);
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function intersects a date range before extracting the day', () => {
  check('DAY(Inputs!H1:H4)', 1);
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function reads the first date from a constant array', () => {
  check('YEAR({43830,2957003})', 2024, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function rejects a year beyond the upper limit', () => {
  check('DATE(10000,1,1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function prioritizes the first error over a later error', () => {
  check('DATE(Inputs!U3,Inputs!U4,1)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function rejects different times of the same truncated day', () => {
  check('DATEDIF(Inputs!H1+0.25,Inputs!H1+0.75,"D")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.75.
test('The DATEDIF function rejects a unit outside the table', () => {
  check('DATEDIF(Inputs!H1,Inputs!H2,"Q")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function rejects a day outside February', () => {
  check('DATEVALUE("2023-02-29")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function rejects an absent date below the 1900 minimum', () => {
  check('DAY(Inputs!U1)', error('#NUM!'));
});

test('The DAYS function uses the error from the end date first', () => {
  check('_xlfn.DAYS(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.79.
test('The DAYS360 function rejects a start date before the 1900 minimum', () => {
  check('DAYS360(Inputs!I1,Inputs!H1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.105.
test('The EDATE function cannot move beyond the last month', () => {
  check('EDATE(2958465,1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.107.
test('The EOMONTH function cannot move before year one', () => {
  check('EOMONTH(-695055,-1)', error('#NUM!'), { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.144.
test('The HOUR function rejects a time on the day before year one', () => {
  check('HOUR(-695055.25)', error('#NUM!'), { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.214.
test('The MINUTE function rejects the first day of year ten thousand', () => {
  check('MINUTE(2958466)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.220.
test('The MONTH function rejects an absent date in the 1900 system', () => {
  check('MONTH(Inputs!U1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.226.
test('The NETWORKDAYS function returns the leftmost date error before the holiday error', () => {
  check('NETWORKDAYS(Inputs!U4,Inputs!H2,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.227.
test('The NETWORKDAYS.INTL function returns the end date error before the holiday error', () => {
  check('NETWORKDAYS.INTL(Inputs!H1,Inputs!U4,1,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.287.
test('The SECOND function rejects serials after the final 1904 day', () => {
  check('SECOND(2957004)', error('#NUM!'), { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function rejects seconds above the inclusive limit', () => {
  check('TIME(0,0,32768)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.323.
test('The TIME function returns the first stored error before conversion', () => {
  check('TIME(Inputs!D3,Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.324.
test('The TIMEVALUE function rejects an impossible minute in a lexical time', () => {
  check('TIMEVALUE("02:61:00")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.344.
test('The WEEKDAY function rejects an undefined start day', () => {
  check('WEEKDAY(Inputs!H1,10)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function rejects an undefined numbering system', () => {
  check('WEEKNUM(Inputs!H1,20)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.347.
test('The WORKDAY function rejects a result on the first day of year ten thousand', () => {
  check('WORKDAY(2958465,1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.348.
test('The WORKDAY.INTL function rejects a result after the last day of the calendar', () => {
  check('WORKDAY.INTL(2958465,1,11)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.351.
test('The YEAR function rejects the serial before the first 1904 date', () => {
  check('YEAR(-695056)', error('#NUM!'), { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.352.
test('The YEARFRAC function rejects an empty date in the 1900 system', () => {
  check('YEARFRAC(Inputs!U1,Inputs!H1,2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.78.
test('The DAY function refuses a date without a defined Transitional mapping', () => {
  reject('DAY(60)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.74.
test('The DATE function refuses an ambiguous historical mapping', () => {
  reject('DATE(1900,2,28)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.345.
test('The WEEKNUM function refuses the unresolved first week in 1900', () => {
  reject('WEEKNUM(61,2)', 'function-not-calculated');
});

test('The DAYS function refuses an unspecified negative fractional date', () => {
  reject('_xlfn.DAYS(Inputs!H1,-0.5)', 'function-not-calculated', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.76.
test('The DATEVALUE function requires regional data for an ambiguous text date', () => {
  reject('DATEVALUE("03/05/2024")', 'text-conversion');
});

// ECMA-376 Part 4, 15.3.4: serial 0 is below the lower limit, serial 1, of the 1900 date system.
// ECMA-376 Part 1, 18.17.7.351 and 18.17.7.344 give #NUM! for a date out of range.
test('The YEAR function rejects an absent date in the 1900 system', () => {
  check('YEAR(Inputs!U1)', error('#NUM!'));
});

test('The WEEKDAY function rejects an absent date in the 1900 system', () => {
  check('WEEKDAY(Inputs!U1)', error('#NUM!'));
});

test('The YEAR function reads an absent date as the base day of the 1904 system', () => {
  check('YEAR(Inputs!U1)', 1904, { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.345: the text and its example disagree for a week of another year.
test('The WEEKNUM function refuses an ISO week of the previous or the next year', () => {
  reject('WEEKNUM(DATE(2006,1,1),21)', 'function-not-calculated');
  reject('WEEKNUM(DATE(2018,12,31),21)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.352: two lengths of the year for a span of at most one year.
test('The YEARFRAC function refuses basis one when the two year lengths differ', () => {
  reject('YEARFRAC(DATE(2004,3,1),DATE(2004,6,1),1)', 'function-not-calculated');
  reject('YEARFRAC(DATE(2004,3,1),DATE(2005,2,1),1)', 'function-not-calculated');
});

test('The YEARFRAC function averages the year lengths for a span of two years', () => {
  check('YEARFRAC(DATE(2004,3,1),DATE(2006,3,1),1)', 730 / (1096 / 3));
});

// ECMA-376 Part 1, 18.17.7.75: MD ignores the months that a borrowed day needs.
test('The DATEDIF function refuses MD when the end day comes before the start day', () => {
  reject('DATEDIF(DATE(2001,1,31),DATE(2001,3,1),"MD")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.227 and 18.17.7.348 state no result for these weekends.
test('The INTL working day functions refuse a weekend outside their tables', () => {
  reject('NETWORKDAYS.INTL(Inputs!H1,Inputs!H4,"0000021")', 'function-not-calculated');
  reject('NETWORKDAYS.INTL(Inputs!H1,Inputs!H4,8)', 'function-not-calculated');
  reject('WORKDAY.INTL(Inputs!H1,1,"1111111")', 'function-not-calculated');
});

test('The NETWORKDAYS function refuses a text cell in its holidays', () => {
  reject('NETWORKDAYS(Inputs!H1,Inputs!H4,Inputs!D3:D4)', 'function-not-calculated');
});
