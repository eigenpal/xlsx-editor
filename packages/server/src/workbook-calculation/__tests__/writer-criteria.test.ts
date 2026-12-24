/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
// Each expected value is counted by hand from the stated cells. A case that the subclause does
// not decide must refuse and keep the stored value.
import { test } from 'bun:test';
import { c, check, error, f, refuse, row } from './writer-functions';

/** Orders: a code, a paid flag, a balance, and an amount. C4 has no cell. */
const orders = [
  {
    name: 'Orders',
    rows:
      row(1, [c('A1', 'Code'), c('B1', 'Paid'), c('C1', 'Balance'), c('D1', 'Amount')]) +
      row(2, [c('A2', 'INV-2024-01'), c('B2', true), c('C2', 5), c('D2', 10)]) +
      row(3, [c('A3', 'inv-2024-02'), c('B3', false), c('C3', 0), c('D3', 20)]) +
      row(4, [c('A4', 'INV-2023-09'), c('B4', true), c('D4', 7)]) +
      row(5, [c('A5', ''), c('B5', 'n/a'), c('C5', 9), c('D5', 40)]),
  },
  {
    name: 'Mixed',
    rows:
      row(1, [c('A1', 1), c('B1', 0)]) +
      row(2, [c('A2', true), c('B2', false)]) +
      row(3, [c('A3', 'TRUE'), c('B3', 12)]),
  },
];

const stock = [
  {
    name: 'Stock',
    rows:
      row(1, [c('A1', '0012'), c('B1', 8)]) +
      row(2, [c('A2', 'B12'), c('B2', 5)]) +
      row(3, [c('A3', 'b12'), c('B3', 3)]) +
      row(4, [c('A4', 'B012'), c('B4', 12)]) +
      row(5, [c('A5', 'B12')]),
  },
];

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF matches complete text codes without case', () => {
  check('COUNTIF(Stock!A1:A4,"B12")', 2, stock);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS matches codes with an explicit equality sign', () => {
  check('COUNTIFS(Stock!A1:A4,"=B12",Stock!B1:B4,">3")', 1, stock);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF reads the code from a cell', () => {
  check('SUMIF(Stock!A1:A4,Stock!A5,Stock!B1:B4)', 8, stock);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS keeps zeros in a text code', () => {
  check('SUMIFS(Stock!B1:B4,Stock!A1:A4,"B012")', 12, stock);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF selects only matching codes', () => {
  check('AVERAGEIF(Stock!A1:A4,"b12",Stock!B1:B4)', 4, stock);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS uses the same code for both rows', () => {
  check('AVERAGEIFS(Stock!B1:B4,Stock!A1:A4,"B12")', 4, stock);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts a literal asterisk on another sheet', () => {
  check('COUNTIF(Inputs!A2:A7,"AL~*")', 1);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts an escaped tilde from a cell criterion', () => {
  check('COUNTIF(Inputs!A2:A7,Inputs!H4)', 1);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF parses a signed integer comparison', () => {
  check('COUNTIF(Inputs!B2:B7,"<=+2")', 3);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF distinguishes plain equality from database prefix criteria', () => {
  check('COUNTIF(Inputs!A2:A7,Inputs!E2)', 1);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts one character following a prefix', () => {
  check('COUNTIF(Inputs!A2:A7,"Al?")', 3);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF accepts repeated wildcard runs', () => {
  check('COUNTIF(Inputs!A2:A7,"a**?*a")', 1);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF returns the error of a range that cannot be evaluated', () => {
  check('COUNTIF(#REF!,">0")', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF refuses an ambiguous empty position', () => {
  refuse('COUNTIF(Inputs!B2:B8,"<>2")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF refuses a locale dependent decimal criterion', () => {
  refuse('COUNTIF(Inputs!B2:B7,">1.2")', 'text-conversion');
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF refuses a wildcard with a non-equality operator', () => {
  refuse('COUNTIF(Inputs!A2:A7,"<>Al*")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS requires both criteria in corresponding positions', () => {
  check('COUNTIFS(Inputs!A2:A7,"AL*",Inputs!B2:B7,">=4")', 2);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS uses two aligned horizontal ranges', () => {
  check('COUNTIFS(Rates!A1:E1,">=0",Rates!A3:E3,"<11")', 2);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS counts zero and missing cells in a numeric range', () => {
  check('COUNTIFS(Inputs!B2:B9,0)', 3);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS counts a sparse position only once across two ranges', () => {
  check('COUNTIFS(Inputs!B2:B9,0,Inputs!C2:C9,0)', 2);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS discards positions that fail a definite condition', () => {
  check('COUNTIFS(Inputs!D4:D6,TRUE,Inputs!B4:B6,4)', 1);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS returns the error of a second range that cannot be evaluated', () => {
  check('COUNTIFS(Inputs!B2:B7,">0",#REF!,">0")', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS refuses a dangling range without a criterion', () => {
  refuse('COUNTIFS(Inputs!B2:B7,2,Inputs!C2:C7)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF sums values matching an escaped question mark', () => {
  check('SUMIF(Inputs!A2:A7,"Al~?",Inputs!C2:C7)', 11);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF trims a larger target to the criteria rectangle', () => {
  check('SUMIF(Inputs!B2:B4,">=-2",Inputs!C2:D7)', 21);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF reduces matching numeric values without a target', () => {
  check('SUMIF(Inputs!B2:B7,"<4")', 0);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF compares signed integer text with a numeric zero', () => {
  check('SUMIF(Inputs!B2:B7,"=-0",Inputs!C2:C7)', 7);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF sums a horizontal range on a different sheet', () => {
  check('SUMIF(Rates!A1:E1,"<0",Rates!A3:E3)', 5);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF returns the error of a range that cannot be evaluated', () => {
  check('SUMIF(#REF!,">0",Inputs!C2:C7)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF preserves an unresolved selected error', () => {
  refuse('SUMIF(Inputs!B4:B6,6,Inputs!D4:D6)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS keeps escaped text criteria separate from a prefix', () => {
  check('SUMIFS(Inputs!C2:C7,Inputs!A2:A7,"Al~*",Inputs!B2:B7,">=2")', 9);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS adds true as one and false as zero', () => {
  check('SUMIFS(Inputs!D4:D5,Inputs!B4:B5,">0")', 1);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS sums the intersection of two constraints on one column', () => {
  check('SUMIFS(Inputs!C2:C7,Inputs!B2:B7,">0",Inputs!B2:B7,"<6")', 20);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS returns zero for disjoint criteria', () => {
  check('SUMIFS(Inputs!C2:C7,Inputs!B2:B7,">4",Inputs!B2:B7,"<0")', 0);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS returns the error of a target that cannot be evaluated', () => {
  check('SUMIFS(#REF!,Inputs!B2:B7,">0")', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS refuses a different target extent', () => {
  refuse('SUMIFS(Inputs!C2,Inputs!B2:B7,">0")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF averages one-character wildcard matches', () => {
  check('AVERAGEIF(Inputs!A2:A7,"Al?",Inputs!C2:C7)', 11);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF uses zero when averaging nonnegative values', () => {
  check('AVERAGEIF(Inputs!B2:B7,">=0")', 4);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF uses the top left of an oversized rectangle', () => {
  check('AVERAGEIF(Inputs!B2:B4,">=-2",Inputs!C2:D7)', 7);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF treats a blank criterion cell as zero', () => {
  check('AVERAGEIF(Inputs!B2:B7,Inputs!D2,Inputs!C2:C7)', 7);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF excludes a missing position beside numeric zero', () => {
  check('AVERAGEIF(Inputs!B2:B8,"=0",Inputs!C2:C8)', 7);
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF returns a division error when no row is selected', () => {
  check('AVERAGEIF(Inputs!B2:B7,">100",Inputs!C2:C7)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS matches both the text pattern and numeric bound', () => {
  check('AVERAGEIFS(Inputs!C2:C7,Inputs!A2:A7,"Al*",Inputs!B2:B7,">2")', 12);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS uses true as one in a criteria range', () => {
  check('AVERAGEIFS(Inputs!C4:C5,Inputs!D4:D5,1)', 11);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS uses false as zero in a criteria range', () => {
  check('AVERAGEIFS(Inputs!C4:C5,Inputs!D4:D5,0)', 9);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS keeps a selected numeric zero in the denominator', () => {
  check('AVERAGEIFS(Inputs!B2:B7,Inputs!B2:B7,"<=2")', 0);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS returns a division error when no row is selected', () => {
  check('AVERAGEIFS(Inputs!C2:C7,Inputs!B2:B7,">4",Inputs!B2:B7,"<0")', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS refuses a target extent outside the compared shape', () => {
  refuse('AVERAGEIFS(Inputs!C2,Inputs!B2:B7,">0")', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF refuses an empty target argument', () => {
  refuse('SUMIF(Inputs!B2:B7,">=0",)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF refuses an empty target argument', () => {
  refuse('AVERAGEIF(Inputs!B2:B7,">=0",)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.20.
test('AVERAGEIF averages the weights of two selected rows', () => {
  check('AVERAGEIF(Inputs!B2:B7,">4",Inputs!C2:C7)', 14);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS averages the weights for the selected quantities', () => {
  check('AVERAGEIFS(Inputs!C2:C7,Inputs!B2:B7,">=4")', 13);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts positive quantities', () => {
  check('COUNTIF(Inputs!B2:B7,">0")', 4);
});

// ECMA-376 Part 1, 18.17.7.56.
test('COUNTIFS counts quantities between two bounds', () => {
  check('COUNTIFS(Inputs!B2:B7,">0",Inputs!B2:B7,"<=4")', 2);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF sums the weights of two selected rows', () => {
  check('SUMIF(Inputs!B2:B7,">4",Inputs!C2:C7)', 28);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS sums weights with a positive quantity', () => {
  check('SUMIFS(Inputs!C2:C7,Inputs!B2:B7,">0")', 48);
});

// ECMA-376 Part 1, 18.17.7.21.
test('AVERAGEIFS aligns two quantity limits with a separate target', () => {
  check('AVERAGEIFS(Inputs!C2:C7,Inputs!B2:B7,">0",Inputs!B2:B7,"<6")', 10);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts the true cells of a column with a text heading', () => {
  check('COUNTIF(Orders!B1:B5,TRUE)', 2, orders);
});

// ECMA-376 Part 1, 18.17.7.307.
test('SUMIF sums the amounts beside true cells', () => {
  check('SUMIF(Orders!B2:B5,TRUE,Orders!D2:D5)', 17, orders);
});

// ECMA-376 Part 1, 18.17.7.308.
test('SUMIFS sums the amounts beside false cells', () => {
  check('SUMIFS(Orders!D2:D5,Orders!B2:B5,FALSE)', 20, orders);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts codes with a digit in a wildcard prefix', () => {
  check('COUNTIF(Orders!A2:A5,"INV-2024*")', 2, orders);
});

// ECMA-376 Part 1, 18.17.7.55 and 18.17.7.307. The text ">1.5" depends on the locale (18.17.2.6).
// The number 1.5 and a comparison in a helper column do not.
const weights = [
  {
    name: 'Weights',
    rows:
      row(1, [c('A1', 1.5), f('B1', 'A1>1.5'), c('C1', 3)]) +
      row(2, [c('A2', 2.25), f('B2', 'A2>1.5'), c('C2', 4)]) +
      row(3, [c('A3', 9), f('B3', 'A3>1.5'), c('C3', 8)]),
  },
];
test('COUNTIF matches a decimal number that is not text', () => {
  check('COUNTIF(Weights!A1:A3,1.5)', 1, weights);
});
test('SUMIF sums the rows that a helper formula marks', () => {
  check('SUMIF(Weights!B1:B3,TRUE,Weights!C1:C3)', 12, weights);
});

// ECMA-376 Part 1, 18.17.7.55. Separators can also occur in a date or a number.
test('COUNTIF selects one code with a wildcard in place of a digit', () => {
  check('COUNTIF(Orders!A2:A5,"INV-2024-?1")', 1, orders);
});
test('COUNTIF matches a complete invoice code in a text column', () => {
  check('COUNTIF(Orders!A2:A5,"INV-2024-01")', 1, orders);
});

// ECMA-376 Part 1, 18.17.7.307 and 18.17.7.308. The same invoice can
// have several transfers. Pay attention to the last day of the period.
const payments = [
  {
    name: 'Transfers',
    rows:
      row(1, [c('A1', 'AP-101'), c('B1', 10), c('C1', 75), c('D1', '1 to 30')]) +
      row(2, [c('A2', 'ap-101'), c('B2', 15), c('C2', 25), c('D2', '31 to 60')]) +
      row(3, [c('A3', 'AP-0101'), c('B3', 14), c('C3', 99), c('D3', '1 to 30')]) +
      row(4, [c('A4', 'AP-101'), c('B4', 16), c('C4', 10), c('D4', '61 plus')]),
  },
];
test('SUMIFS totals transfers for an invoice through the closing day', () => {
  check(
    'SUMIFS(Transfers!C1:C4,Transfers!A1:A4,Transfers!A1,Transfers!B1:B4,"<="&Transfers!B2)',
    100,
    payments
  );
});
test('SUMIF matches the whole age label and keeps its numbers', () => {
  check('SUMIF(Transfers!D1:D4,"=1 TO 30",Transfers!C1:C4)', 174, payments);
  check('SUMIF(Transfers!D1:D4,"61 plus",Transfers!C1:C4)', 10, payments);
});
test('COUNTIFS matches an invoice and an age label on the same row', () => {
  check('COUNTIFS(Transfers!A1:A4,"=AP-101",Transfers!D1:D4,"1 to 30")', 1, payments);
});
test('AVERAGEIF includes both amounts for the same age label', () => {
  check('AVERAGEIF(Transfers!D1:D4,Transfers!D1,Transfers!C1:C4)', 87, payments);
});
test('AVERAGEIFS excludes transfers after the closing day', () => {
  check(
    'AVERAGEIFS(Transfers!C1:C4,Transfers!A1:A4,"ap-101",Transfers!B1:B4,"<=15")',
    50,
    payments
  );
});
test('a separated code cannot decide a comparison against a number', () => {
  refuse('COUNTIF(Transfers!A1:B4,"AP-101")', 'text-conversion', payments);
});

// ECMA-376 Part 1, 18.17.7.307. An empty balance is not above zero under any reading.
test('SUMIF excludes an empty position from a positive comparison', () => {
  check('SUMIF(Orders!C2:C5,">0",Orders!D2:D5)', 50, orders);
});

// ECMA-376 Part 1, 18.17.7.55.
test('COUNTIF counts an empty text and excludes other texts', () => {
  check('COUNTIF(Orders!A2:A5,"")', 1, orders);
});

// ECMA-376 Part 1, 18.17.7.56 and 18.17.7.21 state that an empty cell is 0.
test('COUNTIFS excludes an empty position that is not different from zero', () => {
  check('COUNTIFS(Orders!C2:C5,"<>0")', 2, orders);
});
test('AVERAGEIFS excludes an empty position that is not different from zero', () => {
  check('AVERAGEIFS(Orders!D2:D5,Orders!C2:C5,"<>0")', 25, orders);
});

// ECMA-376 Part 1, 18.17.7.55, 18.17.7.307, 18.17.7.308, 18.17.7.20 and 18.17.7.56.
// The subclauses do not decide these matches. A refusal keeps the previous total visible as old.
for (const [reason, formula] of [
  ['an empty position with a nonzero comparison', 'COUNTIF(Orders!C2:C5,"<>0")'],
  ['an amount beside an empty position', 'SUMIF(Orders!C4:C5,"<>0",Orders!D4)'],
  ['an amount beside an empty position in pairs', 'SUMIFS(Orders!D2:D5,Orders!C2:C5,"<>0")'],
  ['an empty position with an empty text', 'COUNTIF(Orders!C2:C5,"")'],
  ['an equality operator with no operand', 'COUNTIF(Orders!A2:A5,"=")'],
  ['an inequality operator with no operand', 'COUNTIF(Orders!A2:A5,"<>")'],
  ['a true criterion with the number one', 'COUNTIF(Mixed!A1:A2,TRUE)'],
  ['a true criterion with the text of its name', 'COUNTIF(Mixed!A2:A3,TRUE)'],
  ['the number one with a true cell', 'COUNTIF(Mixed!A1:A2,1)'],
  ['a false criterion with zero', 'SUMIFS(Mixed!A1,Mixed!B1,FALSE)'],
  ['a true criterion that AVERAGEIF can ignore', 'AVERAGEIF(Orders!B2:B4,TRUE,Orders!D2:D4)'],
  ['an error criterion', 'COUNTIF(Orders!C2:C3,#N/A)'],
  ['criteria ranges of different shapes', 'COUNTIFS(Orders!C2:C3,5,Orders!D2:D4,10)'],
  ['a wildcard over a number', 'COUNTIF(Mixed!B3,"1*")'],
  ['a heading above a greater-than comparison', 'COUNTIF(Orders!D1:D5,">5")'],
] as const) {
  test('conditions refuse ' + reason, () => {
    refuse(formula, 'function-not-calculated', orders);
  });
}
