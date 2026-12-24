/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.

// ECMA-376 Part 1, 18.17.7.189.
test('LARGE updates the second largest entry after an edit', () => {
  check('LARGE(Inputs!G1:G5,2)', 2, 0, { ref: 'G5', value: 4, after: 4 });
});
test('LARGE reads the position from numeric text', () => {
  check('LARGE(Inputs!G1:G5,"3")', 2);
});
test('LARGE accepts the last position in the sample', () => {
  check('LARGE(Inputs!G1:G5,5)', 0);
});

// ECMA-376 Part 1, 18.17.7.209.
test('MEDIAN counts an inserted value in a sparse range', () => {
  check('MEDIAN(Inputs!P1:P5)', 2, 0, { ref: 'P2', value: 8, after: 3 });
});
test('MEDIAN counts a direct logical value and integer text', () => {
  check('MEDIAN(TRUE,"2",6)', 2);
});
test('MEDIAN returns the first input error', () => {
  check('MEDIAN(3,#N/A,#VALUE!,7)', '#N/A');
});
test('MODE.MULT preserves the first repeated value after a tie changes', () => {
  check('INDEX(_xlfn.MODE.MULT(Inputs!G1:G5),1,1)', 0, 0, { ref: 'G1', value: 2, after: 2 });
});
test('MODE.MULT counts a logical value in a tie', () => {
  check('INDEX(_xlfn.MODE.MULT(1,TRUE,2,2),1,1)', 1);
});
test('MODE.MULT returns only one row for two identical entries', () => {
  check('INDEX(_xlfn.MODE.MULT({-5;-5}),1,1)', -5);
});
test('MODE.SNGL changes the unique mode after a new observation', () => {
  check('_xlfn.MODE.SNGL(Inputs!C1:C5)', 2, 0, { ref: 'C2', value: 4, after: 4 });
});
test('MODE.SNGL counts logical false as a direct zero', () => {
  check('_xlfn.MODE.SNGL(FALSE,0,2,3)', 0);
});
test('MODE.SNGL reads the repeated negative value in a row', () => {
  check('_xlfn.MODE.SNGL({6,-2,7,-2,8})', -2);
});
test('PERCENTILE.EXC interpolates between the first two values', () => {
  check('_xlfn.PERCENTILE.EXC(Inputs!J1:J5,0.25)', 2.5, 0, { ref: 'J1', value: 1, after: 2 });
});
test('PERCENTILE.EXC interpolates between two central values', () => {
  check('_xlfn.PERCENTILE.EXC({9,2,7,5},Inputs!M3)', 6);
});
test('PERCENTILE.EXC skips text and logical entries before interpolation', () => {
  check('_xlfn.PERCENTILE.EXC({9,2,"0",7,TRUE,5},0.5)', 6);
});
test('PERCENTILE.INC interpolates between the last two values', () => {
  check('_xlfn.PERCENTILE.INC(Inputs!J1:J5,0.875)', 9, 0, { ref: 'J5', value: 15, after: 11 });
});
test('PERCENTILE.INC takes a referenced fraction for an unsorted array', () => {
  check('_xlfn.PERCENTILE.INC({9,2,7,5},Inputs!M2)', 4.25);
});
test('PERCENTILE.INC takes the lower endpoint from logical false', () => {
  check('_xlfn.PERCENTILE.INC({9,2,7,5},FALSE)', 2);
});

// ECMA-376 Part 1, 18.17.7.249. The first two cases are its examples.
test('PERCENTRANK truncates one fifteenth to three places', () => {
  check('PERCENTRANK({12,6,7,9,3,8},4)', 0.066);
});
test('PERCENTRANK truncates two fifteenths to three places', () => {
  check('PERCENTRANK({12,6,7,9,3,8},5)', 0.133);
});
test('PERCENTRANK truncates an interpolated rank again after an edit', () => {
  check('PERCENTRANK(Inputs!J1:J5,6,2)', 0.62, 0, { ref: 'J3', value: 4, after: 0.66 });
});
test('PERCENTRANK keeps the maximum rank at fifteen places', () => {
  check('PERCENTRANK({9,2,7,5},9,15)', 1);
});
test('PERCENTRANK keeps the rank of a set and a value with an offset of 1000', () => {
  check('PERCENTRANK({0,1},0.3)', 0.3);
  check('PERCENTRANK({1000,1001},1000.3)', 0.3);
});
test('PERCENTRANK keeps a value just below a boundary below it', () => {
  check('PERCENTRANK({1000,1001},1000.2999999999998)', 0.299);
});
test('PERCENTRANK interpolates between two values with a span above the double range', () => {
  check('PERCENTRANK({-1E308,1E308},0)', 0.5);
});

test('PERCENTRANK.EXC truncates the interpolated position to four places', () => {
  check('_xlfn.PERCENTRANK.EXC(Inputs!J1:J5,4,4)', 0.4166, 0, {
    ref: 'J2',
    value: 4,
    after: 0.3333,
  });
});
test('PERCENTRANK.EXC keeps the rank of a set and a value with an offset of 1000', () => {
  check('_xlfn.PERCENTRANK.EXC({1000,1001},1000.8)', 0.6);
});
test('PERCENTRANK.EXC defaults to three places for an interpolated position', () => {
  check('_xlfn.PERCENTRANK.EXC(Inputs!J1:J5,4)', 0.416);
});
test('PERCENTRANK.EXC ranks the second value in a row of four', () => {
  check('_xlfn.PERCENTRANK.EXC({9,2,7,5},Inputs!A5)', 0.4);
});
test('PERCENTRANK.EXC accepts a test coordinate from text', () => {
  check('_xlfn.PERCENTRANK.EXC(Inputs!J1:J5,"5")', 0.5);
});
test('PERCENTRANK.EXC refuses an empty significance argument', () => {
  refuse('_xlfn.PERCENTRANK.EXC(Inputs!J1:J5,4,)', 'PERCENTRANK.EXC');
});
test('PERCENTRANK.INC saves the interpolated position in an inclusive sample', () => {
  check('_xlfn.PERCENTRANK.INC(Inputs!J1:J5,4,4)', 0.375, 0, { ref: 'J2', value: 4, after: 0.25 });
});
test('PERCENTRANK.INC uses the default precision for an exact rank', () => {
  check('_xlfn.PERCENTRANK.INC(Inputs!J1:J5,4)', 0.375);
});
test('PERCENTRANK.INC ranks the maximum from another sheet', () => {
  check('_xlfn.PERCENTRANK.INC({9,2,7,5},Inputs!B3)', 1);
});
test('PERCENTRANK.INC keeps the rank of a set and a value with an offset of 1000', () => {
  check('_xlfn.PERCENTRANK.INC({1000,1001},1000.3)', 0.3);
});
test('PERCENTRANK.INC keeps the maximum rank at fifteen places', () => {
  check('_xlfn.PERCENTRANK.INC({9,2,7,5},9,15)', 1);
});
test('PERCENTRANK.INC accepts a test value from text', () => {
  check('_xlfn.PERCENTRANK.INC(Inputs!J1:J5,"7")', 0.75);
});
test('PERCENTRANK.INC refuses an empty significance argument', () => {
  refuse('_xlfn.PERCENTRANK.INC(Inputs!J1:J5,4,)', 'PERCENTRANK.INC');
});
test('QUARTILE.EXC interpolates the upper quartile', () => {
  check('_xlfn.QUARTILE.EXC(Inputs!J1:J5,3)', 9, 0, { ref: 'J5', value: 15, after: 11 });
});
test('QUARTILE.EXC uses the lower quartile from a cell', () => {
  check('_xlfn.QUARTILE.EXC({9,2,7,5},Inputs!A1)', 2.75);
});
test('QUARTILE.EXC uses a quartile given as text', () => {
  check('_xlfn.QUARTILE.EXC(Inputs!J1:J5,"2")', 5);
});
test('QUARTILE.INC uses the second element as the lower quartile', () => {
  check('_xlfn.QUARTILE.INC(Inputs!J1:J5,1)', 3, 0, { ref: 'J2', value: 4, after: 4 });
});
test('QUARTILE.INC uses the upper quartile from a cell', () => {
  check('_xlfn.QUARTILE.INC({9,2,7,5},Inputs!A3)', 7.5);
});
test('QUARTILE.INC converts an integer quartile from text', () => {
  check('_xlfn.QUARTILE.INC(Inputs!J1:J5,"3")', 7);
});
test('RANK.AVG averages the descending ranks in a tie', () => {
  check('_xlfn.RANK.AVG(2,Inputs!G1:G5,0)', 2.5, 0, { ref: 'G5', value: 4, after: 3.5 });
});
test('RANK.AVG defaults to descending order', () => {
  check('_xlfn.RANK.AVG(2,Inputs!G1:G5)', 2.5);
});
test('RANK.AVG uses descending order with an empty final slot', () => {
  check('_xlfn.RANK.AVG(2,Inputs!G1:G5,)', 2.5);
});
test('RANK.AVG averages tied positions in ascending order', () => {
  check('_xlfn.RANK.AVG(2,Inputs!G1:G5,1)', 3.5);
});
test('RANK.AVG takes logical true as ascending order', () => {
  check('_xlfn.RANK.AVG(2,Inputs!G1:G5,TRUE)', 3.5);
});
test('RANK.EQ keeps the first descending rank during a tie', () => {
  check('_xlfn.RANK.EQ(2,Inputs!G1:G5,0)', 2, 0, { ref: 'G5', value: 4, after: 3 });
});
test('RANK.EQ defaults to the first descending rank', () => {
  check('_xlfn.RANK.EQ(2,Inputs!G1:G5)', 2);
});
test('RANK.EQ uses descending order with a blank final slot', () => {
  check('_xlfn.RANK.EQ(2,Inputs!G1:G5,)', 2);
});
test('RANK.EQ returns the first ascending rank for a tie', () => {
  check('_xlfn.RANK.EQ(2,Inputs!G1:G5,1)', 3);
});
test('RANK.EQ uses logical true for ascending order', () => {
  check('_xlfn.RANK.EQ(2,Inputs!G1:G5,TRUE)', 3);
});

// ECMA-376 Part 1, 18.17.7.295.
test('SMALL updates a repeated minimum after an edit', () => {
  check('SMALL(Inputs!G1:G5,2)', 0, 0, { ref: 'G5', value: 4, after: 2 });
});
test('SMALL reads a numeric text rank', () => {
  check('SMALL(Inputs!G1:G5,"3")', 2);
});
test('SMALL accepts the last position in the sample', () => {
  check('SMALL(Inputs!G1:G5,5)', 6);
});
