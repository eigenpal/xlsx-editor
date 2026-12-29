/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { expect, test } from 'bun:test';
import { c, check, error, expected, f, manual, refuse, row, session } from './writer-functions';

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK distinguishes an empty cell from an empty string after reopen', () => {
  check('ISBLANK(Inputs!D3)', false);
});

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK inspects an absent cell selected by INDEX', () => {
  check('ISBLANK(INDEX(Inputs!D2:D7,1))', true);
});

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK does not turn numeric zero into a blank', () => {
  check('ISBLANK(Inputs!B3)', false);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR excludes the stored unavailable error', () => {
  check('ISERR(Inputs!D6)', false);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR leaves literal error text unchanged', () => {
  check('ISERR("#DIV/0!")', false);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR inspects an error from a lookup', () => {
  check('ISERR(HLOOKUP(6,Rates!A1:E4,4,FALSE))', true);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR detects an error selected from an array', () => {
  check('ISERROR(INDEX({1,#VALUE!},1,2))', true);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR does not interpret text as an error', () => {
  check('ISERROR("#REF!")', false);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR recognizes a division error inside a chosen argument', () => {
  check('ISERROR(CHOOSE(2,1,1/0))', true);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA recognizes an unavailable error in another sheet', () => {
  check('ISNA(Inputs!D6)', true);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA distinguishes unavailable error text', () => {
  check('ISNA("#N/A")', false);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA rejects the value error category', () => {
  check('ISNA(Rates!D4)', false);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER keeps leading zeroes in text separate from numbers', () => {
  check('ISNUMBER(Inputs!D7)', false);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER inspects the leading array member', () => {
  check('ISNUMBER({-3,TRUE,#N/A})', true);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER does not classify a blank as zero', () => {
  check('ISNUMBER(Inputs!D2)', false);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER does not propagate an error operand', () => {
  check('ISNUMBER(Inputs!D6)', false);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT recognizes an empty inline string', () => {
  check('ISTEXT(Inputs!D3)', true);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT retains the first item of a mixed array', () => {
  check('ISTEXT({"5";5;FALSE})', true);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT distinguishes a logical cell from logical text', () => {
  check('ISTEXT(Inputs!D4)', false);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT reads a value error without changing its type', () => {
  check('ISTEXT(Rates!D4)', false);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT counts an absent cell as nontext', () => {
  check('ISNONTEXT(Inputs!D2)', true);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT does not parse leading zeroes as a number', () => {
  check('ISNONTEXT(Inputs!D7)', false);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT checks the first text in a vertical array', () => {
  check('ISNONTEXT({"x";2})', false);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT classifies a stored error as nontext', () => {
  check('ISNONTEXT(Inputs!D6)', true);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL keeps a false cell distinct from zero', () => {
  check('ISLOGICAL(Inputs!D4)', true);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL does not inspect a later logical array item', () => {
  check('ISLOGICAL({0,FALSE})', false);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL does not treat an error as false', () => {
  check('ISLOGICAL(Rates!D4)', false);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL does not convert the text TRUE', () => {
  check('ISLOGICAL("TRUE")', false);
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN truncates negative fractions toward zero', () => {
  check('ISEVEN(-2.999)', true);
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN reads a negative integer from another sheet', () => {
  check('ISEVEN(Inputs!B2)', true);
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN propagates an error from a reference', () => {
  check('ISEVEN(Inputs!D6)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN accepts the largest odd integer below two to the power 53', () => {
  check('ISEVEN(9007199254740991)', false);
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD truncates a negative fraction toward zero', () => {
  check('ISODD(-3.125)', true);
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD reads a fractional negative number between zero and minus one', () => {
  check('ISODD(-0.75)', false);
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD propagates an error selected from a row', () => {
  check('ISODD(Rates!D4)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD uses the first numeric array item', () => {
  check('ISODD({-9,6})', true);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF preserves the identity of a chosen blank reference', () => {
  check('ISREF(CHOOSE(2,19,Inputs!D2))', true);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF distinguishes a value result from a lookup reference', () => {
  check('ISREF(HLOOKUP(6,Rates!A1:E3,3,FALSE))', false);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF does not parse an address written as text', () => {
  check('ISREF("Inputs!D2")', false);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF distinguishes a failed intersection from a reference', () => {
  check('ISREF((Inputs!B2 Inputs!B4))', false);
});

// ECMA-376 Part 1, 18.17.7.223.
test('N converts a false cell to zero', () => {
  check('N(Inputs!D4)', 0);
});

// ECMA-376 Part 1, 18.17.7.223.
test('N keeps a selected value error', () => {
  check('N(Rates!D4)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.223.
test('N preserves a noninteger negative number', () => {
  check('N(-3.75)', -3.75);
});

// ECMA-376 Part 1, 18.17.7.223.
test('N keeps a numeric string out of numeric conversion', () => {
  check('N(Inputs!D7)', 0);
});

// ECMA-376 Part 1, 18.17.7.224.
test('NA preserves the unavailable error through a selected branch', () => {
  check('IF(Inputs!D5,NA(),7)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.331.
test('TRUE preserves a logical result in a selected branch', () => {
  check('IF(Inputs!D5,TRUE(),0)', true);
});

// ECMA-376 Part 1, 18.17.7.117.
test('FALSE preserves false in a selected branch', () => {
  check('CHOOSE(1,FALSE(),1/0)', false);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE stores the numeric code for an error reference', () => {
  check('TYPE(Inputs!D6)', 16);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE distinguishes a mixed array from its first item', () => {
  check('TYPE({#N/A,FALSE,3})', 64);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE preserves the string type of leading zeroes', () => {
  check('TYPE(Inputs!D7)', 2);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE reports the type of the chosen branch', () => {
  check('TYPE(IF(Inputs!D5,Inputs!D4,17))', 4);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE reads a numeric zero without conversion', () => {
  check('TYPE(Inputs!B3)', 1);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE keeps the numeric code of an error selected from a row', () => {
  check('ERROR.TYPE(Rates!D4)', 3);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE does not parse text as an error constant', () => {
  check('ERROR.TYPE("#N/A")', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns an unavailable error for a blank', () => {
  check('ERROR.TYPE(Inputs!D2)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 1 for #NULL!', () => {
  check('ERROR.TYPE(#NULL!)', 1);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 2 for #DIV/0!', () => {
  check('ERROR.TYPE(#DIV/0!)', 2);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 3 for #VALUE!', () => {
  check('ERROR.TYPE(#VALUE!)', 3);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 4 for #REF!', () => {
  check('ERROR.TYPE(#REF!)', 4);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 5 for #NAME?', () => {
  check('ERROR.TYPE(#NAME?)', 5);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 6 for #NUM!', () => {
  check('ERROR.TYPE(#NUM!)', 6);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 7 for #N/A', () => {
  check('ERROR.TYPE(#N/A)', 7);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE returns code 8 for #GETTING_DATA', () => {
  check('ERROR.TYPE(#GETTING_DATA)', 8);
});

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK treats a calculation error as a value', () => {
  check('ISBLANK(1/0)', false);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR treats a missing cell as an ordinary blank', () => {
  check('ISERR(Inputs!D2)', false);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR reads the first error from a mixed array', () => {
  check('ISERROR({#NUM!,TRUE})', true);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL distinguishes an empty cell from a logical false value', () => {
  check('ISLOGICAL(Inputs!D2)', false);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA distinguishes an empty cell from unavailable data', () => {
  check('ISNA(Inputs!D2)', false);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA checks the first item in a column of errors', () => {
  check('ISNA({#N/A;#NUM!})', true);
});

// ECMA-376 Part 1, 18.17.7.223.
test('N converts only the first logical item of a mixed array', () => {
  check('N({TRUE,"-3",5})', 1);
});

// ECMA-376 Part 1, 18.17.7.224.
test('NA passes an unavailable error to the enclosing conditional', () => {
  check('IFERROR(NA(),Inputs!B7)', 8);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE reports a calculation error as type 16', () => {
  check('TYPE(2/0)', 16);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE uses the first item of a horizontal array of two errors', () => {
  check('ERROR.TYPE({#REF!,#N/A})', 4);
});

// ECMA-376 Part 1, 18.17.7.110.
test('ERROR.TYPE classifies division by zero', () => {
  check('ERROR.TYPE(1/0)', 2);
});

// ECMA-376 Part 1, 18.17.7.117.
test('FALSE returns a logical constant', () => {
  check('FALSE()', false);
});

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK recognizes an absent cell', () => {
  check('ISBLANK(Inputs!D2)', true);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR recognizes division by zero', () => {
  check('ISERR(1/0)', true);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR recognizes the unavailable error', () => {
  check('ISERROR(#N/A)', true);
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN recognizes an even integer', () => {
  check('ISEVEN(8)', true);
});

// ECMA-376 Part 1, 18.17.7.178.
test('ISLOGICAL recognizes a logical constant', () => {
  check('ISLOGICAL(TRUE)', true);
});

// ECMA-376 Part 1, 18.17.7.179.
test('ISNA recognizes an unavailable result', () => {
  check('ISNA(NA())', true);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT recognizes a numeric cell', () => {
  check('ISNONTEXT(Inputs!B7)', true);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER recognizes a numeric quantity', () => {
  check('ISNUMBER(Inputs!B2)', true);
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD recognizes an odd integer', () => {
  check('ISODD(9)', true);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF recognizes a cell reference', () => {
  check('ISREF(Inputs!C7)', true);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT recognizes a code cell', () => {
  check('ISTEXT(Inputs!A3)', true);
});

// ECMA-376 Part 1, 18.17.7.223.
test('N converts a logical constant to one', () => {
  check('N(TRUE)', 1);
});

// ECMA-376 Part 1, 18.17.7.224.
test('NA returns the unavailable error', () => {
  check('NA()', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.331.
test('TRUE returns a logical constant', () => {
  check('TRUE()', true);
});

// ECMA-376 Part 1, 18.17.7.334.
test('TYPE returns the code for a logical constant', () => {
  check('TYPE(TRUE)', 4);
});

// ECMA-376 Part 1, 18.17.7.174.
test('ISBLANK preserves an empty formula string', () => {
  check('ISBLANK("")', false);
});

// ECMA-376 Part 1, 18.17.7.175.
test('ISERR excludes the unavailable formula error', () => {
  check('ISERR(NA())', false);
});

// ECMA-376 Part 1, 18.17.7.176.
test('ISERROR detects division by zero', () => {
  check('ISERROR(1/0)', true);
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN truncates before testing parity', () => {
  check('ISEVEN(4.875)', true);
});

// ECMA-376 Part 1, 18.17.7.181.
test('ISNUMBER distinguishes a logical cell from a number', () => {
  check('ISNUMBER(Inputs!D5)', false);
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD truncates the positive fraction before testing parity', () => {
  check('ISODD(3.75)', true);
});

// ECMA-376 Part 1, 18.17.7.186.
test('ISTEXT treats a zero-length formula string as text', () => {
  check('ISTEXT("")', true);
});

// ECMA-376 Part 1, 18.17.7.180.
test('ISNONTEXT excludes a zero-length formula string', () => {
  check('ISNONTEXT("")', false);
});

// ECMA-376 Part 1, 18.17.7.185.
test('ISREF recognizes a repeated area in a union', () => {
  check('ISREF((Inputs!D2,Inputs!D2))', true);
});

// 18.17.7.177 and 18.17.7.183 state a result for a number only. No committed fixture decides the
// other values, or a number with two integer parts. A refusal keeps the stored value.
// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN refuses an empty cell', () => {
  refuse('ISEVEN(Inputs!D2)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD refuses an empty cell', () => {
  refuse('ISODD(Inputs!D2)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN refuses a text cell with digits', () => {
  refuse('ISEVEN(Inputs!D7)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD refuses a text cell', () => {
  refuse('ISODD(Inputs!A2)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD refuses a logical cell', () => {
  refuse('ISODD(Inputs!D5)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.177.
test('ISEVEN refuses a number with two integer parts', () => {
  refuse('ISEVEN(4.35*100)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.183.
test('ISODD refuses a number with two integer parts', () => {
  refuse('ISODD(4.35*100)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.223. The example N(A10:A11) is 0 when A10 is FALSE and A11 is 321, and it
// names no formula cell. So the result cannot depend on the row of the formula.
test('N reads the first cell of a range from each row', () => {
  const formulas = ['B10', 'B11', 'B20'];
  const book = session(
    manual([
      {
        name: 'Result',
        rows:
          row(10, [c('A10', false), f('B10', 'N(A10:A11)')]) +
          row(11, [c('A11', 321), f('B11', 'N(A10:A11)')]) +
          row(20, [f('B20', 'N(A10:A11)')]),
      },
    ])
  );
  expect(book.run().result.complete).toBe(true);
  expect(formulas.map((ref) => book.read(ref))).toEqual([0, 0, 0].map(expected));
  book.edit('A10', { type: 'number', value: 8 }, 'Result');
  book.run();
  expect(formulas.map((ref) => book.read(ref))).toEqual([8, 8, 8].map(expected));
  const saved = book.save();
  expect(saved.incomplete).toBe(false);
  const reopened = session(saved.bytes);
  for (const ref of formulas) expect(reopened.stored(ref)).toMatchObject({ stored: expected(8) });
  reopened.dispose();
  book.dispose();
});

// ECMA-376 Part 1, 18.17.7.334 states the type of a reference to a single cell only.
test('TYPE refuses a range of several cells', () => {
  refuse('TYPE(Rates!D4:E4)', 'outside-subset');
});
