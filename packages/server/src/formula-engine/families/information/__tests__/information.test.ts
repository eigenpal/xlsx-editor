/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The information family over the synthetic sheet of `eval.ts`. Each expectation is a literal:
// an example of ECMA-376 Part 1, 18.17.7, or a synthetic case at a stated cell. The type rules of
// 18.17.2.6 and the table of 18.17.7.334 decide the type of a logical value.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { PROBES, cellAt, evaluate, value } from './eval';

type Case = readonly [formula: string, cell: string, expected: string];

/** Evaluate each case at its cell. `H2` is column H, row 2. */
function check(cases: readonly Case[], cells = PROBES) {
  for (const [formula, cell, expected] of cases) {
    const at = cellAt(cell[0]!, Number(cell.slice(1)));
    expect([formula, cell, value(formula, { at, cells })]).toEqual([formula, cell, expected]);
  }
}

describe('constants', () => {
  test('TRUE, FALSE and NA take no argument (18.17.7.331, 18.17.7.117, 18.17.7.224)', () => {
    check([
      ['TRUE()', 'H1', 'TRUE'],
      ['FALSE()', 'H1', 'FALSE'],
      ['TRUE()+0', 'H2', '1'],
      ['FALSE()+0', 'H2', '0'],
      ['NA()', 'H1', '#N/A'],
      ['IF(ISNA(NA()),"T","F")', 'H2', '"T"'],
      ['ISNA(NA())', 'H3', 'TRUE'],
    ]);
  });
});

describe('ERROR.TYPE (18.17.7.110)', () => {
  test('each error value has its code, and any other value is #N/A', () => {
    check([
      ['ERROR.TYPE(1/0)', 'H1', '2'],
      ['ERROR.TYPE(Z1)', 'H2', '#N/A'],
      ['ERROR.TYPE(Z2)', 'H3', '#N/A'],
      ['ERROR.TYPE(Z3)', 'H4', '#N/A'],
      ['ERROR.TYPE(Z4)', 'H5', '#N/A'],
      ['ERROR.TYPE(Z5)', 'H6', '7'],
      ['ERROR.TYPE(Y1:Y3)', 'I2', '#N/A'],
      ['ERROR.TYPE(NA())', 'H7', '7'],
      ['ERROR.TYPE("a")', 'H9', '#N/A'],
      ['ERROR.TYPE(INDEX(A1:A2,3))', 'H10', '4'],
      ['ERROR.TYPE(#NULL!)', 'H11', '1'],
      ['ERROR.TYPE(A1:A5 B1:B5)', 'H12', '1'],
      ['ERROR.TYPE(1+"x")', 'H13', '3'],
      ['ERROR.TYPE(NoSuchName)', 'H14', '5'],
      ['ERROR.TYPE(1)', 'H15', '#N/A'],
      ['ERROR.TYPE(#NUM!)', 'H2', '6'],
      ['ERROR.TYPE(#GETTING_DATA)', 'H2', '8'],
    ]);
    // The example of the subclause: A1 evaluates to #DIV/0!.
    check([['ERROR.TYPE(A1)', 'H2', '2']], { A1: { error: '#DIV/0!' } });
  });

  test('a call that the engine does not calculate stays unsupported', () => {
    check([['ERROR.TYPE(SQRT(-1))', 'H8', 'function-not-calculated SQRT']]);
  });
});

describe('value tests (18.17.7.174 to 18.17.7.181, 18.17.7.186)', () => {
  test('ISBLANK is TRUE only for an empty cell', () => {
    check([
      ['ISBLANK(A1)', 'H1', 'FALSE'],
      ['ISBLANK(Z1)', 'H2', 'TRUE'],
      ['ISBLANK(Z2)', 'H3', 'FALSE'],
      ['ISBLANK(Z3)', 'H4', 'FALSE'],
      ['ISBLANK(Z4)', 'H5', 'FALSE'],
      ['ISBLANK(Z5)', 'H6', 'FALSE'],
      ['ISBLANK(Y1:Y3)', 'I2', 'FALSE'],
      ['ISBLANK(1/0)', 'H7', 'FALSE'],
      ['ISBLANK("")', 'H8', 'FALSE'],
      ['ISBLANK(B1:B5)', 'H9', 'FALSE'],
      ['ISBLANK({1,"a"})', 'H10', 'FALSE'],
    ]);
    // The examples: A10 empty, then A10 holding 123.
    check([['ISBLANK(A10)', 'H2', 'TRUE']], {});
    check([['ISBLANK(A10)', 'H2', 'FALSE']], { A10: 123 });
  });

  test('ISERR, ISERROR and ISNA divide the error values at #N/A', () => {
    const rows: [string, string, string, string, string][] = [
      // formula argument, cell, ISERR, ISERROR, ISNA
      ['A1', 'H1', 'FALSE', 'FALSE', 'FALSE'],
      ['Z1', 'H2', 'FALSE', 'FALSE', 'FALSE'],
      ['Z2', 'H3', 'FALSE', 'FALSE', 'FALSE'],
      ['Z3', 'H4', 'FALSE', 'FALSE', 'FALSE'],
      ['Z4', 'H5', 'FALSE', 'FALSE', 'FALSE'],
      ['Z5', 'H6', 'FALSE', 'TRUE', 'TRUE'],
      ['1/0', 'H7', 'TRUE', 'TRUE', 'FALSE'],
      ['""', 'H8', 'FALSE', 'FALSE', 'FALSE'],
      ['B1:B5', 'H9', 'TRUE', 'TRUE', 'FALSE'],
      ['{1,"a"}', 'H10', 'FALSE', 'FALSE', 'FALSE'],
      ['NA()', 'H11', 'FALSE', 'TRUE', 'TRUE'],
    ];
    for (const [arg, cell, err, error, na] of rows)
      check([
        [`ISERR(${arg})`, cell, err],
        [`ISERROR(${arg})`, cell, error],
        [`ISNA(${arg})`, cell, na],
      ]);
    check([
      ['ISERR(Y1:Y3)', 'I2', 'FALSE'],
      ['ISERROR(Y1:Y3)', 'I2', 'FALSE'],
      ['ISNA(Y1:Y3)', 'I2', 'FALSE'],
    ]);
  });

  test('ISLOGICAL, ISNUMBER, ISTEXT and ISNONTEXT read the type of one value', () => {
    const rows: [string, string, string, string, string, string][] = [
      // formula argument, cell, ISLOGICAL, ISNUMBER, ISTEXT, ISNONTEXT
      ['A1', 'H1', 'FALSE', 'TRUE', 'FALSE', 'TRUE'],
      ['Z1', 'H2', 'FALSE', 'FALSE', 'FALSE', 'TRUE'],
      // ISNUMBER(Z2): a logical value is no number (18.17.2.6).
      ['Z2', 'H3', 'TRUE', 'FALSE', 'FALSE', 'TRUE'],
      ['Z3', 'H4', 'FALSE', 'FALSE', 'TRUE', 'FALSE'],
      ['Z4', 'H5', 'FALSE', 'FALSE', 'TRUE', 'FALSE'],
      ['Z5', 'H6', 'FALSE', 'FALSE', 'FALSE', 'TRUE'],
    ];
    for (const [arg, cell, logical, number, text, nontext] of rows)
      check([
        [`ISLOGICAL(${arg})`, cell, logical],
        [`ISNUMBER(${arg})`, cell, number],
        [`ISTEXT(${arg})`, cell, text],
        [`ISNONTEXT(${arg})`, cell, nontext],
      ]);
    check([
      ['ISLOGICAL(Y1:Y3)', 'I2', 'FALSE'],
      ['ISNUMBER(Y1:Y3)', 'I2', 'TRUE'],
      ['ISTEXT(Y1:Y3)', 'I2', 'FALSE'],
      ['ISNONTEXT(Y1:Y3)', 'I2', 'TRUE'],
      // The examples of the subclauses, with the first element of an array.
      ['ISLOGICAL(TRUE)', 'H7', 'TRUE'],
      ['ISLOGICAL({TRUE,2})', 'H8', 'TRUE'],
      ['ISLOGICAL({2,TRUE})', 'H9', 'FALSE'],
      ['ISNUMBER(10.56)', 'H7', 'TRUE'],
      ['ISNUMBER({1,"ABC"})', 'H8', 'TRUE'],
      ['ISNUMBER({"ABC",1})', 'H9', 'FALSE'],
      ['ISTEXT("ABC")', 'H7', 'TRUE'],
      ['ISTEXT({1,"ABC"})', 'H8', 'FALSE'],
      ['ISTEXT({"ABC",1})', 'H9', 'TRUE'],
      ['ISNONTEXT("ABC")', 'H7', 'FALSE'],
      ['ISNONTEXT({1,"ABC"})', 'H8', 'TRUE'],
      ['ISNONTEXT({"ABC",1})', 'H9', 'FALSE'],
      // Further cases.
      ['ISLOGICAL(1/0)', 'H10', 'FALSE'],
      ['ISLOGICAL("")', 'H11', 'FALSE'],
      ['ISLOGICAL(B1:B5)', 'H12', 'FALSE'],
      ['ISLOGICAL({1,"a"})', 'H13', 'FALSE'],
      ['ISNUMBER(1/0)', 'H10', 'FALSE'],
      ['ISNUMBER("")', 'H11', 'FALSE'],
      ['ISNUMBER(B1:B5)', 'H12', 'FALSE'],
      ['ISNUMBER({1,"a"})', 'H13', 'TRUE'],
      ['ISNUMBER("1")', 'H14', 'FALSE'],
      ['ISTEXT(1/0)', 'H10', 'FALSE'],
      ['ISTEXT("")', 'H11', 'TRUE'],
      ['ISTEXT(B1:B5)', 'H12', 'FALSE'],
      ['ISTEXT({1,"a"})', 'H13', 'FALSE'],
      ['ISNONTEXT(1/0)', 'H10', 'TRUE'],
      ['ISNONTEXT("")', 'H11', 'FALSE'],
      ['ISNONTEXT(B1:B5)', 'H12', 'TRUE'],
      ['ISNONTEXT({1,"a"})', 'H13', 'TRUE'],
    ]);
    // The examples that name A10.
    check(
      [
        ['ISLOGICAL(A10)', 'H2', 'FALSE'],
        ['ISNONTEXT(A10)', 'H2', 'TRUE'],
        ['ISTEXT(A10)', 'H2', 'FALSE'],
      ],
      { A10: 123 }
    );
    check([['ISNUMBER(A10)', 'H2', 'FALSE']], { A10: 'ABC' });
  });
});

describe('ISEVEN and ISODD (18.17.7.177, 18.17.7.183)', () => {
  test('the parity of the truncated number, and the error values', () => {
    const rows: [string, string, string, string][] = [
      // formula argument, cell, ISEVEN, ISODD
      ['A1', 'H1', 'FALSE', 'TRUE'],
      ['Z5', 'H6', '#N/A', '#N/A'],
      ['12.456', 'H7', 'TRUE', 'FALSE'],
      ['1/0', 'H8', '#DIV/0!', '#DIV/0!'],
      ['B1:B5', 'H10', '#VALUE!', '#VALUE!'],
      ['{1,"a"}', 'H11', 'FALSE', 'TRUE'],
      ['-1', 'H12', 'FALSE', 'TRUE'],
      ['0', 'H13', 'TRUE', 'FALSE'],
      ['-2.5', 'H14', 'TRUE', 'FALSE'],
    ];
    for (const [arg, cell, even, odd] of rows)
      check([
        [`ISEVEN(${arg})`, cell, even],
        [`ISODD(${arg})`, cell, odd],
      ]);
    check([
      ['ISEVEN(Y1:Y3)', 'I2', 'TRUE'],
      ['ISODD(Y1:Y3)', 'I2', 'FALSE'],
    ]);
    // The examples: A10 holds -15.
    check(
      [
        ['ISEVEN(A10)', 'H2', 'FALSE'],
        ['ISODD(A10)', 'H2', 'TRUE'],
      ],
      { A10: -15 }
    );
  });

  test('boundaries of the truncation', () => {
    check([
      // A double of 2^53 or more is an even integer.
      ['ISEVEN(9007199254740992)', 'H2', 'TRUE'],
      ['ISODD(1E+308)', 'H2', 'FALSE'],
      // -0.9 truncates to zero, and 3.99 to 3.
      ['ISEVEN(-0.9)', 'H2', 'TRUE'],
      ['ISODD(3.99)', 'H2', 'TRUE'],
      // (0.1+0.2)*10 is 3.0000000000000004: both readings have the integer part 3.
      ['ISODD((0.1+0.2)*10)', 'H2', 'TRUE'],
    ]);
  });

  test('a number with two integer parts is refused', () => {
    check([
      // 4.35*100 is 434.99999999999994, and (0.7+0.1)*10 is 7.999999999999999.
      ['ISODD(4.35*100)', 'H2', 'function-not-calculated ISODD'],
      ['ISEVEN(4.35*100)', 'H2', 'function-not-calculated ISEVEN'],
      ['ISEVEN(-(0.7+0.1)*10)', 'H2', 'function-not-calculated ISEVEN'],
    ]);
  });

  test('an empty cell, a text and a logical value have no evidence and are refused', () => {
    for (const arg of ['Z1', 'Z2', 'Z3', 'Z4', '""', '"2"', '"x"', 'TRUE', '{"a",1}'])
      check([
        [`ISEVEN(${arg})`, 'H2', 'function-not-calculated ISEVEN'],
        [`ISODD(${arg})`, 'H2', 'function-not-calculated ISODD'],
      ]);
  });
});

describe('ISREF (18.17.7.185)', () => {
  test('a reference is TRUE without a read; every other value is FALSE', () => {
    check([
      ['ISREF(A1)', 'H1', 'TRUE'],
      ['ISREF(Z1)', 'H2', 'TRUE'],
      ['ISREF(Z2)', 'H3', 'TRUE'],
      ['ISREF(Z3)', 'H4', 'TRUE'],
      ['ISREF(Z4)', 'H5', 'TRUE'],
      ['ISREF(Z5)', 'H6', 'TRUE'],
      ['ISREF(Y1:Y3)', 'I2', 'TRUE'],
      ['ISREF("ABC")', 'H7', 'FALSE'],
      ['ISREF(1/0)', 'H8', 'FALSE'],
      ['ISREF("")', 'H9', 'FALSE'],
      ['ISREF(B1:B5)', 'H10', 'TRUE'],
      ['ISREF({1,"a"})', 'H11', 'FALSE'],
      ['ISREF("A1")', 'H12', 'FALSE'],
      ['ISREF(A1:B2 D4)', 'H14', 'FALSE'],
      ['ISREF(NoSuchName)', 'H15', 'FALSE'],
      ['ISREF((A1,B1))', 'H16', 'TRUE'],
    ]);
    for (const formula of ['ISREF(A1:A5)', 'ISREF(Z1)', 'ISREF((A1,B1))'])
      expect([formula, evaluate(formula).reads]).toEqual([formula, 0]);
  });

  test('a dynamic reference stays unsupported outside a connected run', () => {
    check([['ISREF(INDIRECT("A1"))', 'H13', 'outside-subset dynamic-range']]);
  });
});

describe('N (18.17.7.223)', () => {
  test('numbers, logical values and errors convert; anything else is 0', () => {
    check([
      ['N(10.5)', 'H1', '10.5'],
      ['N(Z1)', 'H2', '0'],
      ['N(Z2)', 'H3', '1'],
      ['N(Z3)', 'H4', '0'],
      ['N(Z4)', 'H5', '0'],
      ['N(Z5)', 'H6', '#N/A'],
      ['N("ABC")', 'H7', '0'],
      ['N(TRUE)', 'H8', '1'],
      ['N({12.5,13.6})', 'H10', '12.5'],
      ['N({12.5,13.6,56.9})', 'H10', '12.5'],
      ['N(A1*2)', 'H11', '2'],
    ]);
    check([['N(A10)', 'H2', '-1234']], { A10: -1234 });
    check([['N(A10)', 'H2', '0']], { A10: 'ABC' });
    check([['N(A10)', 'H2', '0']], { A10: false });
    check([['N(A10)', 'H2', '#N/A']], { A10: { error: '#N/A' } });
  });

  test('a range gives its first cell at each formula cell', () => {
    // The example N(A10:A11) is 0 when A10 is FALSE and A11 is 321. It names no formula cell.
    for (const cell of ['B10', 'B11', 'B20'])
      check([['N(A10:A11)', cell, '0']], { A10: false, A11: 321 });
    for (const cell of ['I1', 'I2', 'I9']) check([['N(Y1:Y3)', cell, '1']]);
    // The first cell can be empty, a text or an error. A later cell never replaces it.
    check([
      ['N(Z1:Z5)', 'H3', '0'],
      ['N(B1:B5)', 'H9', '0'],
      ['N(Z5:Z6)', 'H9', '#N/A'],
      ['N(A:A)', 'H3', '1'],
    ]);
    expect(evaluate('N(A:A)', { at: cellAt('H', 3) }).reads).toBe(1);
  });

  test('several areas, and an operator on a range, are not calculated', () => {
    check([
      ['N((A1,B1))', 'H2', 'outside-subset array-operation'],
      ['N(A1:A3*2)', 'H2', 'outside-subset array-operation'],
    ]);
  });
});

describe('TYPE (18.17.7.334)', () => {
  test('the type code of a value, or of the cell of a reference', () => {
    check([
      ['TYPE(1)', 'H1', '1'],
      ['TYPE(Z1)', 'H2', '1'],
      // The table of the subclause gives 4 for a logical value.
      ['TYPE(Z2)', 'H3', '4'],
      ['TYPE(Z3)', 'H4', '2'],
      ['TYPE(Z4)', 'H5', '2'],
      ['TYPE(Z5)', 'H6', '16'],
      ['TYPE(10.5)', 'H7', '1'],
      ['TYPE("ABC")', 'H8', '2'],
      // The example of the subclause gives 4.
      ['TYPE(TRUE)', 'H9', '4'],
      ['TYPE(5/0)', 'H10', '16'],
      ['TYPE({1,2,3})', 'H11', '64'],
      // The example of the subclause gives 64.
      ['TYPE({TRUE,2.5,#N/A})', 'H12', '64'],
      ['TYPE(IF(10>5,"Yes",20))', 'H13', '2'],
      ['TYPE(IF(10<5,"Yes",20))', 'H14', '1'],
      ['TYPE("a")', 'H15', '2'],
      ['TYPE(NA())', 'H16', '16'],
      ['TYPE({1,2})', 'H17', '64'],
      ['TYPE(B1)', 'H19', '2'],
      ['TYPE(B1:B1)', 'H19', '2'],
    ]);
    check([['TYPE(A10)', 'H2', '1']], { A10: 7 });
    check([['TYPE(A10)', 'H2', '2']], { A10: 'text' });
    check([['TYPE(A10)', 'H2', '4']], { A10: true });
    check([['TYPE(A10)', 'H2', '16']], { A10: { error: '#REF!' } });
  });

  test('a range of several cells is not calculated, with or without an intersection', () => {
    for (const [formula, cell] of [
      ['TYPE(A1:A5)', 'H18'],
      ['TYPE(A1:A5)', 'H2'],
      ['TYPE(Y1:Y3)', 'I2'],
      ['TYPE(1:1)', 'A9'],
    ] as const) {
      check([[formula, cell, 'outside-subset array-operation']]);
      const at = cellAt(cell[0]!, Number(cell.slice(1)));
      expect(evaluate(formula, { at }).reads).toBe(0);
    }
  });

  test('a reference of several areas is not calculated', () => {
    check([
      ['TYPE((A1,B1))', 'H2', 'outside-subset array-operation'],
      // The first area has no cell in row 9; the call still does not calculate several areas.
      ['TYPE((A1:A2,B1))', 'H9', 'outside-subset array-operation'],
    ]);
  });
});

describe('controls', () => {
  test('without the family, each name stays not calculated', () => {
    for (const name of entries().keys()) {
      const formula =
        name === 'TRUE' || name === 'FALSE' || name === 'NA' ? `${name}()` : `${name}(1)`;
      expect(value(formula, { family: false })).toBe(`function-not-calculated ${name}`);
    }
  });

  test('the family holds the 17 standard names and no extension', () => {
    expect([...entries().keys()].sort()).toEqual(
      'ERROR.TYPE FALSE ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISREF ISTEXT N NA TRUE TYPE'.split(
        ' '
      )
    );
    for (const formula of [
      'IFNA(1,2)',
      '_xlfn.IFNA(1,2)',
      'IFS(TRUE,1)',
      'SWITCH(1,1,2)',
      'XOR(TRUE)',
    ])
      expect(value(formula)).toStartWith('function-not-calculated ');
    expect(entries()).toBe(entries());
  });

  test('argument counts outside an entry are not calculated', () => {
    check([
      ['TRUE(1)', 'H2', 'function-not-calculated TRUE'],
      ['NA(1)', 'H2', 'function-not-calculated NA'],
      ['ISBLANK()', 'H2', 'function-not-calculated ISBLANK'],
      ['ISREF(A1,A2)', 'H2', 'function-not-calculated ISREF'],
      ['TYPE(,)', 'H2', 'function-not-calculated TYPE'],
    ]);
    for (const name of entries().keys()) {
      if (name === 'TRUE' || name === 'FALSE' || name === 'NA') continue;
      expect(value(`${name}(1,2)`)).toBe(`function-not-calculated ${name}`);
    }
  });

  test('an unsupported argument is returned as it is, never tested', () => {
    const cells = { A1: 'unknown' as const };
    for (const name of entries().keys()) {
      if (name === 'TRUE' || name === 'FALSE' || name === 'NA') continue;
      expect([name, value(`${name}(A1)`, { cells })]).toEqual([
        name,
        name === 'ISREF' ? 'TRUE' : 'unknown-input A1',
      ]);
    }
    check([
      ['ISERROR("1.5"+1)', 'H2', 'text-conversion'],
      ['ISREF(INDIRECT("A1"))', 'H2', 'outside-subset dynamic-range'],
    ]);
  });

  test('in an argument of several values, a value of several cells is not calculated', () => {
    for (const name of ['ISBLANK', 'ISERROR', 'N', 'ERROR.TYPE', 'ISEVEN', 'TYPE'])
      expect([name, value(`SUM(${name}(A1:A3))`)]).toEqual([
        name,
        'outside-subset array-operation',
      ]);
    check([['SUM(TYPE({1,2}))', 'H2', 'outside-subset array-operation']]);
  });
});

describe('work', () => {
  test('each node and each read is one step, and a cap stops the run', () => {
    // The call, the reference, and the read of Z1.
    expect(evaluate('ISBLANK(Z1)')).toMatchObject({ value: 'TRUE', steps: 3, reads: 1 });
    // The call and the reference; ISREF reads no cell.
    expect(evaluate('ISREF(Z1)')).toMatchObject({ value: 'TRUE', steps: 2, reads: 0 });
    expect(value('ISBLANK(Z1)', { limits: { maxRunSteps: 2 } })).toBe('limit');
    expect(value('ISBLANK(Z1)', { limits: { maxRunSteps: 3 } })).toBe('TRUE');
    // The three items of an array argument are one step each.
    expect(evaluate('TYPE({1,2,3})')).toMatchObject({ value: '64', steps: 5 });
    expect(value('TYPE({1,2,3})', { limits: { maxRunSteps: 4 } })).toBe('limit');
  });

  test('a whole column reads only its existing cells', () => {
    const run = evaluate('ISBLANK(A:A)', { at: cellAt('H', 3) });
    expect(run).toMatchObject({ value: 'FALSE', reads: 1 });
    expect(evaluate('ISREF(A:A)').reads).toBe(0);
  });
});
