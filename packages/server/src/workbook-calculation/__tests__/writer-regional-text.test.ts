/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, reject } from './regional-inputs';

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function writes the integer example from the standard using a worksheet input', () => {
  check('BAHTTEXT(Inputs!C4-Inputs!K1)', 'หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function saves both baht and satang', () => {
  check('BAHTTEXT(Inputs!C4)', 'หนึ่งพันสองร้อยสามสิบสี่บาทห้าสิบสตางค์');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function carries a rounded fraction into the next whole baht', () => {
  check('BAHTTEXT(20.999)', 'ยี่สิบเอ็ดบาทถ้วน');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function omits a negative sign when the rounded amount is zero', () => {
  check('BAHTTEXT(-0.001)', 'ศูนย์บาทถ้วน');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function uses the logical true as one baht', () => {
  check('BAHTTEXT(Inputs!F1)', 'หนึ่งบาทถ้วน');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function takes the amount from the intersecting row', () => {
  check('BAHTTEXT(Inputs!J1:J4)', 'หนึ่งบาทถ้วน');
});

// ECMA-376 Part 1, 18.17.7.22.
test('The BAHTTEXT function keeps the input error in the cache', () => {
  check('BAHTTEXT(Inputs!U4)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.11.
test('The ASC function saves mixed full width letters and digits as single width', () => {
  check('ASC(Inputs!E4)', 'W9');
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function preserves a control code through the string escape', () => {
  check('CHAR(Inputs!B2)', '\b');
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function removes controls on both sides of XML punctuation', () => {
  check('CLEAN(CHAR(1)&Inputs!E1&CHAR(31))', 'Ab&<');
});

// ECMA-376 Part 1, 18.17.7.41.
test('The CODE function saves the upper character code for the test profile', () => {
  check('CODE(CHAR(Inputs!J4))', 255);
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function saves a negative amount with a trailing currency symbol with a supplied region', () => {
  check('DOLLAR(-Inputs!C4,2)', '-1.234,50 €', { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function saves a logical result for escaped XML punctuation', () => {
  check('EXACT(Inputs!E1,"Ab&<")', true);
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function saves a negative number without group separators', () => {
  check('FIXED(-Inputs!C4,2,TRUE)', '-1234.50');
});

// ECMA-376 Part 1, 18.17.7.187.
test('The JIS function converts letters to full width', () => {
  check('JIS(LEFT(Inputs!E1,2))', 'Ａｂ');
});

test('The JIS function keeps digits and punctuation without a letter unchanged', () => {
  check('JIS("12")', '12');
  check('JIS("12"&RIGHT(Inputs!E1,2))', '12&<');
});

// The subclause gives no result for a digit or a punctuation mark beside a letter.
test('The JIS function refuses other half-width characters beside a letter', () => {
  reject('JIS("A1")', 'function-not-calculated');
  reject('JIS(Inputs!E1)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function counts ASCII separators as bytes', () => {
  check('LENB(Inputs!E3)', 5);
});

// ECMA-376 Part 1, 18.17.7.211.
test('The MIDB function extracts a separator and an adjacent ASCII letter', () => {
  check('MIDB(Inputs!E3,2,2)', '|b');
});

// ECMA-376 Part 1, 18.17.7.262.
test('The PROPER function starts new words after digits and punctuation', () => {
  check('PROPER("tWO-3fOLD "&Inputs!L4)', 'Two-3Fold Xml');
});

// ECMA-376 Part 1, 18.17.7.272.
test('The REPLACE function inserts XML punctuation without deleting characters', () => {
  check('REPLACE(Inputs!L4,2,0,Inputs!E1)', 'XAb&<ML');
});

// ECMA-376 Part 1, 18.17.7.273.
test('The REPLACEB function appends replacement bytes beyond the input length', () => {
  check('REPLACEB(Inputs!L4,7,2,Inputs!E1)', 'XMLAb&<');
});

// ECMA-376 Part 1, 18.17.7.274.
test('The REPT function keeps repeated angle brackets and ampersands', () => {
  check('REPT(Inputs!E1,2)', 'Ab&<Ab&<');
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function changes only the second matching separator', () => {
  check('SUBSTITUTE(Inputs!E3,"|","&",2)', 'a|b&c');
});

// ECMA-376 Part 1, 18.17.7.315.
test('The T function keeps error shaped text separate from an error value', () => {
  check('T("#N/A")', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function saves the same month and minute codes in their distinct positions', () => {
  check('TEXT(NOW(),"yyyy-mm-dd hh:mm:ss")', '2024-02-29 18:00:00', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function keeps fixed currency symbols under a comma decimal profile', () => {
  check('USDOLLAR(-Inputs!C4,2)', '($1,234.50)', { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function reads a number with a comma decimal and period groups with a supplied region', () => {
  check('VALUE(Inputs!N2)', 1234.5, { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function saves the two outer characters of a referenced text', () => {
  check('LEFTB(Inputs!E1,2)', 'Ab');
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function takes one character when the count is omitted', () => {
  check('LEFTB(Inputs!E1)', 'A');
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function takes zero bytes for a written empty count', () => {
  check('LEFTB(Inputs!E1,)', '');
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function uses zero for an absent count cell', () => {
  check('LEFTB(Inputs!E1,Inputs!U1)', '');
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function returns the first input error before the count error', () => {
  check('LEFTB(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function saves the two outer characters of a referenced text', () => {
  check('RIGHTB(Inputs!E1,2)', '&<');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function takes one character when the count is omitted', () => {
  check('RIGHTB(Inputs!E1)', '<');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function takes zero bytes for a written empty count', () => {
  check('RIGHTB(Inputs!E1,)', '');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function uses zero for an absent count cell', () => {
  check('RIGHTB(Inputs!E1,Inputs!U1)', '');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function returns the first input error before the count error', () => {
  check('RIGHTB(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function finds a repeated separator after a noninitial start', () => {
  check('FIND("|",Inputs!E3,3)', 4);
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function begins at the first character by default', () => {
  check('FIND("|",Inputs!E3)', 2);
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function rejects a written empty start position', () => {
  check('FIND("|",Inputs!E3,)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function converts a text start position to a number', () => {
  check('FIND("|",Inputs!E3,Inputs!M1)', 2);
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function keeps the search text error before the start position error', () => {
  check('FIND("|",Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function treats a question mark literally', () => {
  check('FIND("?","AB?C")', 3);
});

// ECMA-376 Part 1, 18.17.7.119.
test('The FIND function distinguishes uppercase from lowercase', () => {
  check('FIND("B",Inputs!E3)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function finds a repeated separator after a noninitial start', () => {
  check('FINDB("|",Inputs!E3,3)', 4);
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function begins at the first character by default', () => {
  check('FINDB("|",Inputs!E3)', 2);
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function rejects a written empty start position', () => {
  check('FINDB("|",Inputs!E3,)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function converts a text start position to a number', () => {
  check('FINDB("|",Inputs!E3,Inputs!M1)', 2);
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function keeps the search text error before the start position error', () => {
  check('FINDB("|",Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function treats a question mark literally', () => {
  check('FINDB("?","AB?C")', 3);
});

// ECMA-376 Part 1, 18.17.7.120.
test('The FINDB function distinguishes uppercase from lowercase', () => {
  check('FINDB("B",Inputs!E3)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function finds a repeated separator after a noninitial start', () => {
  check('SEARCH("|",Inputs!E3,3)', 4);
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function begins at the first character by default', () => {
  check('SEARCH("|",Inputs!E3)', 2);
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function rejects a written empty start position', () => {
  check('SEARCH("|",Inputs!E3,)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function converts a text start position to a number', () => {
  check('SEARCH("|",Inputs!E3,Inputs!M1)', 2);
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function keeps the search text error before the start position error', () => {
  check('SEARCH("|",Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function matches an escaped question mark literally', () => {
  check('SEARCH("~?","AB?C")', 3);
});

// ECMA-376 Part 1, 18.17.7.285.
test('The SEARCH function folds case across a one character wildcard', () => {
  check('SEARCH("A?B",Inputs!E3)', 1);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function finds a repeated separator after a noninitial start', () => {
  check('SEARCHB("|",Inputs!E3,3)', 4);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function begins at the first character by default', () => {
  check('SEARCHB("|",Inputs!E3)', 2);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function rejects a written empty start position', () => {
  check('SEARCHB("|",Inputs!E3,)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function converts a text start position to a number', () => {
  check('SEARCHB("|",Inputs!E3,Inputs!M1)', 2);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function keeps the search text error before the start position error', () => {
  check('SEARCHB("|",Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function matches an escaped question mark literally', () => {
  check('SEARCHB("~?","AB?C")', 3);
});

// ECMA-376 Part 1, 18.17.7.286.
test('The SEARCHB function folds case across a one character wildcard', () => {
  check('SEARCHB("A?B",Inputs!E3)', 1);
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function prints two decimal places by default with a supplied region', () => {
  check('DOLLAR(Inputs!C4)', '$1,234.50', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function rounds to the nearest whole unit with an empty count with a supplied region', () => {
  check('DOLLAR(Inputs!C4,)', '$1,235', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function prints two decimal places by default', () => {
  check('FIXED(Inputs!C4)', '1,234.50');
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function retains two decimal places before the suppression flag', () => {
  check('FIXED(Inputs!C4,,TRUE)', '1234.50');
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function keeps grouping by default', () => {
  check('FIXED(Inputs!C4,3)', '1,234.500');
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function keeps grouping with a written empty flag', () => {
  check('FIXED(Inputs!C4,1,)', '1,234.5');
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function uses the standard two places without regional inputs', () => {
  check('USDOLLAR(Inputs!C4)', '$1,234.50');
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function refuses an empty decimal argument', () => {
  reject('USDOLLAR(Inputs!C4,)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function replaces every matching separator by default', () => {
  check('SUBSTITUTE(Inputs!E3,"|","&")', 'a&b&c');
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function rejects an empty occurrence argument', () => {
  check('SUBSTITUTE(Inputs!E3,"|","&",)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function preserves the amount error before the decimal count error', () => {
  check('DOLLAR(Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function uses zero places for a blank count cell with a supplied region', () => {
  check('DOLLAR(Inputs!C4,Inputs!U1)', '$1,235', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function preserves the amount error before the decimal count error', () => {
  check('FIXED(Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function uses zero places for a blank count cell', () => {
  check('FIXED(Inputs!C4,Inputs!U1)', '1,235');
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function preserves the amount error before the decimal count error', () => {
  check('USDOLLAR(Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.336.
test('The USDOLLAR function uses zero places for a blank count cell', () => {
  check('USDOLLAR(Inputs!C4,Inputs!U1)', '$1,235');
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function honors the parentheses profile for negative amounts with a supplied region', () => {
  check('DOLLAR(-Inputs!C4,1)', '($1,234.5)', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function groups with periods and rounds hundreds before appending currency with a supplied region', () => {
  check('DOLLAR(Inputs!C4,-2)', '1.200 €', { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.7.124.
test('The FIXED function keeps ten decimal places on a binary fraction', () => {
  check('FIXED(0.000244140625,10)', '0.0002441406');
});

// ECMA-376 Part 1, 18.17.7.315.
test('The T function returns empty text for a logical cell', () => {
  check('T(Inputs!F1)', '');
});

// ECMA-376 Part 1, 18.17.7.315.
test('The T function preserves an explicitly stored empty string', () => {
  check('T(Inputs!U2)', '');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function selects the second section for a negative amount with a supplied region', () => {
  check('TEXT(Inputs!C3,"0.00;(0.00)")', '(0.13)', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function selects the zero section for zero', () => {
  check('TEXT(Inputs!I1,"0;0;""nil""")', 'nil');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the text section separate from numeric sections', () => {
  check('TEXT(Inputs!E1,"0;0;0;""id=""@")', 'id=Ab&<');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function groups and rounds with the injected separators with a supplied region', () => {
  check('TEXT(Inputs!C4,"#,##0.00")', '1.234,50', { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function writes a two digit exponent after rounding with a supplied region', () => {
  check('TEXT(Inputs!C4,"0.00E+00")', '1.23E+03', { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function reads the leap day of the 1900 system', () => {
  check('TEXT(TODAY(),"yyyy-mm-dd")', '2024-02-29');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function reads serial zero at the 1904 base day', () => {
  check('TEXT(0,"yyyy-mm-dd")', '1904-01-01', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function reads a time independent of the workbook date base with a supplied region', () => {
  check('VALUE("06:00:00")', 0.25, { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function keeps the same number under the period decimal profile with a supplied region', () => {
  check('VALUE(Inputs!N1)', 1234.5, { locale: 'point' });
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function preserves the lowest code as escaped text', () => {
  check('CHAR(Inputs!J1)', '\u0001');
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function keeps the last character of the single byte profile', () => {
  check('CHAR(Inputs!J4)', 'ÿ');
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function retains a control outside the removed block', () => {
  check('CLEAN(CHAR(31)&CHAR(127)&CHAR(32))', ' ');
});

// ECMA-376 Part 1, 18.17.7.274.
test('The REPT function returns a zero length string for no repetitions', () => {
  check('REPT(Inputs!E1,0)', '');
});

// ECMA-376 Part 1, 18.17.7.304.
test('The SUBSTITUTE function keeps a text without a match for any occurrence', () => {
  check('SUBSTITUTE(Inputs!E3,"+","?",3)', 'a|b|c');
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function distinguishes a composed letter from its decomposed spelling', () => {
  check('EXACT("é","é")', false);
});

// ECMA-376 Part 1, 18.17.7.262.
test('The PROPER function capitalizes a letter after an apostrophe', () => {
  check('PROPER("o\'NEIL")', "O'Neil");
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function uses empty text for an absent operand', () => {
  check('CLEAN(Inputs!U1)', '');
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function compares integer text to its decimal value', () => {
  check('EXACT(Inputs!A1,"3")', true);
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function converts a negative integer to three bytes', () => {
  check('LENB(Inputs!D2+0)', 3);
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function formats a logical true as a number', () => {
  check('TEXT(Inputs!F1,"000")', '001');
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function reads signed digits with spaces around them', () => {
  check('VALUE(" "&Inputs!D2&" ")', -12);
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function keeps an error from a referenced code', () => {
  check('CHAR(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.41.
test('The CODE function rejects an empty first character', () => {
  check('CODE(Inputs!U2)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.112.
test('The EXACT function keeps the first comparison error', () => {
  check('EXACT(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function returns the leftmost error before processing the format', () => {
  check('TEXT(Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function rejects a word in place of a number', () => {
  check('VALUE(Inputs!D3)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.11.
test('The ASC function keeps an error from a referenced text cell', () => {
  check('ASC(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.40.
test('The CLEAN function keeps an error from a referenced text cell', () => {
  check('CLEAN(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.187.
test('The JIS function keeps an error from a referenced text cell', () => {
  check('JIS(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function keeps an error from a referenced text cell', () => {
  check('LENB(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.262.
test('The PROPER function keeps an error from a referenced text cell', () => {
  check('PROPER(Inputs!U3)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.192.
test('The LEFTB function requires a byte profile for non ASCII input', () => {
  reject('LEFTB(Inputs!E4,1)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.276.
test('The RIGHTB function requires a byte profile for non ASCII input', () => {
  reject('RIGHTB(Inputs!E4,1)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.194.
test('The LENB function requires a byte profile for non ASCII input', () => {
  reject('LENB(Inputs!E4)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.211.
test('The MIDB function requires a byte profile for non ASCII input', () => {
  reject('MIDB(Inputs!E4,1,1)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.94.
test('The DOLLAR function requires explicit currency symbols', () => {
  reject('DOLLAR(Inputs!C4,1)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function requires explicit number separators', () => {
  reject('TEXT(Inputs!C4,"0.00")', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function refuses an ambiguous historical serial', () => {
  reject('TEXT(60,"yyyy-mm-dd")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.41.
test('The CODE function requires a code page outside the supported character set', () => {
  reject('CODE(Inputs!E4)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function requires regional data for a decimal string', () => {
  reject('VALUE(Inputs!N2)', 'text-conversion');
});

// ECMA-376 Part 1, 18.17.7.322 and 18.17.4: a text that names a number or a date is that value.
test('The TEXT function reads a decimal text with a supplied region', () => {
  check('TEXT("12.5","0")', '13', { locale: 'point' });
});

test('The TEXT function reads a grouped text cell with a supplied region', () => {
  check('TEXT(Inputs!N2,"0.00")', '1234,50', { locale: 'comma' });
});

test('The TEXT function reads a percent text with a supplied region', () => {
  check('TEXT("12.5%","0.000")', '0.125', { locale: 'point' });
});

test('The TEXT function reads the year of an ISO date text', () => {
  check('TEXT("2024-02-29","yyyy")', '2024');
});

test('The TEXT function reads an ISO date text in the 1904 system', () => {
  check('TEXT("2024-02-29T18:00","d/m/yy h:mm")', '29/2/24 18:00', { date1904: true });
});

test('The TEXT function reads digits with spaces around them', () => {
  check('TEXT(" 12 ","000")', '012');
});

test('The TEXT function returns a text without a digit unchanged', () => {
  check('TEXT(Inputs!D4,"0.0")', '  A  b  ');
});

test('The TEXT function refuses a text that can be a number or a date', () => {
  for (const text of ['12.5', '1,234', '50%', '3/4/2024', 'Mar 5'])
    reject(`TEXT("${text}","0")`, 'text-conversion');
  reject('TEXT("3/4/2024","yyyy")', 'text-locale', { locale: 'point' });
});

test('The TEXT function refuses a year of a blank date in the 1900 system', () => {
  reject('TEXT(Inputs!U1,"yyyy")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.322 gives 13:36:29 for 13:36:28.8.
test('The TEXT function rounds the seconds that it shows', () => {
  check('TEXT(1234.567,"yyyy-mm-dd hh:mm:ss")', '1903-05-18 13:36:29');
});

test('The TEXT function refuses a rounding that moves the shown date', () => {
  reject('TEXT(45000.999999,"yyyy-mm-dd hh:mm:ss")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.119, 18.17.7.120, 18.17.7.285 and 18.17.7.286.
test('The FIND function finds an empty text in a blank cell', () => {
  check('FIND("",Inputs!U1)', 1);
});

test('The FINDB function finds an empty text in a blank cell', () => {
  check('FINDB("",Inputs!U1)', 1);
});

test('The SEARCH function finds an empty text in a blank cell', () => {
  check('SEARCH("",Inputs!U1)', 1);
});

test('The SEARCHB function finds an empty text in a blank cell', () => {
  check('SEARCHB("",Inputs!U1)', 1);
});

test('The FIND function rejects a start outside a blank cell', () => {
  check('FIND("",Inputs!U1,2)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.337.
test('The VALUE function refuses a second sign', () => {
  for (const text of ['+-5', '++5', '-$-5'])
    reject(`VALUE("${text}")`, 'text-locale', { locale: 'point' });
});

test('The VALUE function refuses a blank cell', () => {
  reject('VALUE(Inputs!U1)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.124 names commas and shows a period, and names no locale.
test('The FIXED function refuses symbols with another role in the supplied region', () => {
  reject('FIXED(1.234,3)', 'text-locale', { locale: 'comma' });
  reject('FIXED(1234,0)', 'text-locale', { locale: 'comma' });
});

test('The FIXED function writes digits without separators in any supplied region', () => {
  check('FIXED(Inputs!C4,0,TRUE)', '1235', { locale: 'comma' });
});

// ECMA-376 Part 1, 18.17.2.6: strings of up to 32,767 characters.
test('The REPT and SUBSTITUTE functions refuse a result above the text length', () => {
  reject('REPT("a",32768)', 'function-not-calculated');
  reject('SUBSTITUTE(REPT("a",20000),"a","bb")', 'function-not-calculated');
});

test('The REPT function saves the longest text', () => {
  check('REPT("a",32767)', 'a'.repeat(32767));
});

// ECMA-376 Part 1, 18.17.7.304: the example replaces every match for an occurrence of ten.
test('The SUBSTITUTE function refuses an occurrence after the last match', () => {
  reject('SUBSTITUTE("abcaaabca","a","",10)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.35.
test('The CHAR function refuses a code outside its range', () => {
  reject('CHAR(Inputs!I1)', 'function-not-calculated');
  reject('CHAR(Inputs!J4+1)', 'function-not-calculated');
});
