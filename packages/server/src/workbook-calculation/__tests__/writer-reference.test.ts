/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
// fixtures/calculated.json distinguishes MatchEmptyType and VlookupEmptyFlag from omitted arguments.
import { check, error, refuse } from './writer-functions';

// ECMA-376 Part 1, 18.17.7.6 and 18.17.2.3.
test('ADDRESS persists an escaped sheet name and relative column', () => {
  check('ADDRESS(17,28,2,TRUE,"One\'s List")', "'One''s List'!AB$17");
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS uses a row index and a column index on another sheet', () => {
  check('ADDRESS(ROW(Inputs!C7),COLUMN(Inputs!C7),3)', '$C7');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS uses the default reference type with an R1C1 flag', () => {
  check('ADDRESS(9,27,,FALSE)', 'R9C27');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS keeps the default style with a sheet name', () => {
  check('ADDRESS(8,27,4,,"Inputs")', 'Inputs!AA8');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS emits a relative R1C1 row and absolute column', () => {
  check('ADDRESS(9,27,3,FALSE)', 'R[9]C27');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS rejects a reference type above the allowed range', () => {
  check('ADDRESS(9,27,5)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS retains the count of disjoint ranges on one sheet', () => {
  check('AREAS((Inputs!A2:A3,Inputs!C4:C5,Inputs!B7))', 3);
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS counts the nonempty intersection as one area', () => {
  check('AREAS((Inputs!A2:B5 Inputs!B3:C4))', 1);
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS propagates a failed intersection', () => {
  check('AREAS((Inputs!A2 Inputs!B3))', error('#NULL!'));
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE preserves chosen text even with an error in another branch', () => {
  check('CHOOSE(3,1/0,NA(),Inputs!A3)', 'Alpha');
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE truncates the positive selector before the result read', () => {
  check('CHOOSE(2.875,0,Inputs!B7,1/0)', 8);
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE selects a whole range for a numeric reduction', () => {
  check('SUM(CHOOSE(2,Inputs!C2:C4,Inputs!C5:C7))', 39);
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE preserves the selected error alone', () => {
  check('CHOOSE(2,#NUM!,#REF!,1/0)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN selects a column of the second area', () => {
  check('COLUMN(INDEX((Inputs!A2:A4,Inputs!C3:C5),1,1,2))', 3);
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN rejects disjoint columns', () => {
  check('COLUMN((Inputs!B2,Inputs!E2))', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.43.
test('COLUMNS counts columns in a non-square mixed array', () => {
  check('COLUMNS({1,"x",3;TRUE,FALSE,#N/A})', 3);
});

// ECMA-376 Part 1, 18.17.7.43.
test('COLUMNS reports a null intersection for a disjoint range', () => {
  check('COLUMNS((Inputs!B2,Inputs!E2))', error('#NULL!'));
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW uses the first row of a selected column range', () => {
  check('ROW(INDEX(Inputs!B3:C7,0,1))', 3);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW rejects disjoint rows', () => {
  check('ROW((Inputs!B2,Inputs!B7))', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.282.
test('ROWS counts rows from a selected column range', () => {
  check('ROWS(INDEX(Inputs!B3:C7,0,1))', 5);
});

// ECMA-376 Part 1, 18.17.7.282.
test('ROWS rejects a reference with separated areas', () => {
  check('ROWS((Inputs!B2,Inputs!B7))', error('#NULL!'));
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP uses a vertical result vector with horizontal search keys', () => {
  check('LOOKUP(6,Rates!A1:E1,Inputs!C2:C6)', 11);
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP searches the first row of a wide array', () => {
  check('LOOKUP(4,{-3,3,5;12,14,16})', 14);
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP searches the first column of a square array', () => {
  check('LOOKUP(8,{2,13;7,16})', 16);
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP takes the final value on an exact upper endpoint', () => {
  check('LOOKUP(9,Rates!A1:E1,Rates!A2:E2)', 'pi');
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP propagates an error in the selected result vector', () => {
  check('LOOKUP(7,Rates!A1:E1,Rates!A4:E4)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP refuses a vector with unsorted numeric keys', () => {
  refuse('LOOKUP(2,{2,4;1,3;9,5})', 'unsorted-lookup');
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP refuses a result vector of a different extent', () => {
  refuse('LOOKUP(5,Rates!A1:E1,Inputs!C2:C4)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH finds the first occurrence of a repeated text key', () => {
  check('MATCH("TAG",Rates!A5:E5,0)', 4);
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH chooses the descending predecessor position', () => {
  check('MATCH(1,{9,6,0,-2,-8},-1)', 2);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX preserves the error from a selected second area', () => {
  check('INDEX((Rates!A1:E1,Rates!A4:E4),1,4,2)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX returns one reference to a conditional aggregate', () => {
  check('SUMIF(INDEX(Inputs!B2:C7,0,1),">4")', 14);
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP stores a logical output selected by an exact numeric key', () => {
  check('VLOOKUP(4,Inputs!B2:D7,3,FALSE)', true);
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP finds an escaped tilde in another sheet', () => {
  check('VLOOKUP("Al~~",Inputs!A2:C7,3,FALSE)', 13);
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS converts two positive numeric strings to indexes', () => {
  check('ADDRESS("13","27",2)', 'AA$13');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS defaults to two absolute indexes', () => {
  check('ADDRESS(12,54)', '$BB$12');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS uses A1 style when only the reference type is supplied', () => {
  check('ADDRESS(12,54,4)', 'BB12');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS keeps a local address with an empty sheet name argument', () => {
  check('ADDRESS(12,54,1,FALSE,)', 'R12C54');
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS counts a single absent cell at the last worksheet coordinate', () => {
  check('AREAS(Inputs!XFD1048576)', 1);
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS keeps the text of a cell reference unresolved', () => {
  refuse('AREAS("Inputs!B2")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN inspects the final column without reading its contents', () => {
  check('COLUMN(Inputs!XFD1)', 16384);
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN uses the formula column to choose a branch', () => {
  check('CHOOSE(COLUMN(),Inputs!C7,0)', 15);
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN keeps a string argument unresolved', () => {
  refuse('COLUMN("Inputs!B2")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.43 and 18.17.2.4.
test('COLUMNS counts a scalar string as an array of one column', () => {
  check('COLUMNS("Inputs!B2:C7")', 1);
});

// ECMA-376 Part 1, 18.17.7.43.
test('COLUMNS counts the width of a horizontal selection', () => {
  check('COLUMNS(INDEX(Rates!A1:E3,2,0))', 5);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW reads the row of a chosen blank cell', () => {
  check('ROW(CHOOSE(2,Rates!A1,Inputs!D2))', 2);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW uses the formula row to choose a conditional value', () => {
  check('CHOOSE(ROW(),Inputs!B2,0)', -2);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW keeps a numeric argument unresolved', () => {
  refuse('ROW(3)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.282.
test('ROWS counts the row at the final worksheet coordinate', () => {
  check('ROWS(Inputs!XFD1048576)', 1);
});

// ECMA-376 Part 1, 18.17.7.282 and 18.17.2.4.
test('ROWS counts a logical value as an array of one row', () => {
  check('ROWS(FALSE)', 1);
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP returns numeric zero for a missing result cell', () => {
  check('LOOKUP(0,Rates!A1:E1,Rates!A4:E4)', 0);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX rejects a third area when the reference holds two', () => {
  check('INDEX((Inputs!B2:B3,Inputs!C2:C3),1,1,3)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX converts a numeric text row selector', () => {
  check('INDEX(Inputs!B2:C7,"4",2)', 11);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX returns the entire first area to a reduction', () => {
  check('SUM(INDEX((Inputs!B2:B5,Inputs!C2:C5)))', 4);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX uses only a column number with a single row', () => {
  check('INDEX(Rates!A3:E3,,4)', 7);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX selects a row in one column', () => {
  check('INDEX(Inputs!C2:C7,3)', 9);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX selects a row in the second single-column area', () => {
  check('INDEX((Inputs!B2:B7,Inputs!C2:C7),3,,2)', 9);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX selects the first area without its number', () => {
  check('INDEX((Inputs!B2:B7,Inputs!C2:C7),3,1)', 2);
});

// ECMA-376 Part 1, 18.17.7.166.
test('INDEX uses the first area with an empty area number', () => {
  check('INDEX((Inputs!B2:B7,Inputs!C2:C7),4,1,)', 4);
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH finds an exact key at the left endpoint', () => {
  check('MATCH(-8,Rates!A1:E1,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH reports a search value outside the ascending range', () => {
  check('MATCH(-9,Rates!A1:E1,1)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH uses a textual zero for the exact mode', () => {
  check('MATCH(6,Rates!A1:E1,"0")', 4);
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH uses ascending order without a third argument', () => {
  check('MATCH(5,Rates!A1:E1)', 3);
});

// ECMA-376 Part 1, 18.17.7.204.
test('MATCH uses exact mode when the third argument is empty', () => {
  check('MATCH(5,Rates!A1:E1,)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP reads the last matching row in a sorted numeric column', () => {
  check('VLOOKUP(8,Inputs!B2:C7,2,FALSE)', 15);
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP converts a textual column index', () => {
  check('VLOOKUP(-2,Inputs!B2:C7,"2",FALSE)', 5);
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP uses ascending order when the flag is absent', () => {
  check('VLOOKUP(5,Inputs!B2:C7,2)', 11);
});

// ECMA-376 Part 1, 18.17.7.343.
test('VLOOKUP uses exact mode when the fourth argument is empty', () => {
  check('VLOOKUP(5,Inputs!B2:C7,2,)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS formats two absolute coordinates', () => {
  check('ADDRESS(5,7)', '$G$5');
});

// ECMA-376 Part 1, 18.17.7.10.
test('AREAS counts a contiguous block once', () => {
  check('AREAS(Inputs!A2:C7)', 1);
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE selects a number from the second branch', () => {
  check('CHOOSE(2,5,11,17)', 11);
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN finds the column of a cell', () => {
  check('COLUMN(Inputs!D2)', 4);
});

// ECMA-376 Part 1, 18.17.7.43.
test('COLUMNS counts columns across two rows', () => {
  check('COLUMNS(Inputs!A2:C3)', 3);
});

// ECMA-376 Part 1, 18.17.7.202.
test('LOOKUP takes the nearest lower quantity in a sorted column', () => {
  check('LOOKUP(5,Inputs!B2:B7,Inputs!C2:C7)', 11);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW finds the row of a cell', () => {
  check('ROW(Inputs!D5)', 5);
});

// ECMA-376 Part 1, 18.17.7.282.
test('ROWS counts the rows of a rectangular block', () => {
  check('ROWS(Inputs!B2:C7)', 6);
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS formats the final worksheet position', () => {
  check('ADDRESS(1048576,16384)', '$XFD$1048576');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS rejects a row below one', () => {
  check('ADDRESS(0,7)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS rejects a column below one', () => {
  check('ADDRESS(5,0)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE selects the final branch and skips a division error', () => {
  check('CHOOSE(3,1/0,0,17)', 17);
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE rejects an index below one', () => {
  check('CHOOSE(0,2,3)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.42.
test('COLUMN returns the only column in a vertical range', () => {
  check('COLUMN(Inputs!D2:D7)', 4);
});

// ECMA-376 Part 1, 18.17.7.43.
test('COLUMNS counts every column in one row', () => {
  check('COLUMNS(Inputs!A3:XFD3)', 16384);
});

// ECMA-376 Part 1, 18.17.7.281.
test('ROW returns the last worksheet row number', () => {
  check('ROW(Inputs!A1048576)', 1048576);
});

// ECMA-376 Part 1, 18.17.7.282.
test('ROWS counts every row in one column', () => {
  check('ROWS(Inputs!C:C)', 1048576);
});

// ECMA-376 Part 1, 18.17.7.39.
test('CHOOSE refuses an index with two integer parts', () => {
  refuse('CHOOSE((0.7+0.1)*10-5,2,3,5)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.6.
test('ADDRESS refuses a row number with two integer parts', () => {
  refuse('ADDRESS((0.7+0.1)*10,7)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.6 states a result for an omitted sheet name, not for a text of length 0.
test('ADDRESS refuses a sheet name of length zero', () => {
  refuse('ADDRESS(5,7,1,TRUE,"")', 'function-not-calculated');
  refuse('ADDRESS(5,7,1,TRUE,Inputs!D3)', 'function-not-calculated');
});
