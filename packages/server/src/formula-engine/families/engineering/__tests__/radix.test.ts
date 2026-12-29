/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The radix conversions (ECMA-376 Part 1, 18.17.7.29 to 18.17.7.31, 18.17.7.84 to 18.17.7.86,
// 18.17.7.140 to 18.17.7.142 and 18.17.7.237 to 18.17.7.239), through the connected function
// table of an evaluation. Each expectation is a literal: an example of the subclause, or the
// two's complement worked by hand.
import { describe, expect, test } from 'bun:test';
import { run, SHARED, value } from './engineering-eval';

describe('the examples of the subclauses', () => {
  test.each([
    ['BIN2DEC(111)', '7'],
    ['BIN2DEC(11111111)', '255'],
    ['BIN2DEC(1111111110)', '-2'],
    ['BIN2DEC(1000000000)', '-512'],
    ['BIN2HEX(1)', '"1"'],
    ['BIN2HEX(1,4)', '"0001"'],
    ['BIN2HEX(111111)', '"3F"'],
    ['BIN2HEX(1111000000)', '"FFFFFFFFC0"'],
    ['BIN2HEX(1000000000,3)', '"FFFFFFFE00"'],
    ['BIN2OCT(1)', '"1"'],
    ['BIN2OCT(1,4)', '"0001"'],
    ['BIN2OCT(111111)', '"77"'],
    ['BIN2OCT(1111000000)', '"7777777700"'],
    ['BIN2OCT(1000000000,3)', '"7777777000"'],
    ['DEC2BIN(23)', '"10111"'],
    ['DEC2BIN(-256)', '"1100000000"'],
    ['DEC2BIN(18,7)', '"0010010"'],
    ['DEC2HEX(23)', '"17"'],
    ['DEC2HEX(-256)', '"FFFFFFFF00"'],
    ['DEC2HEX(18,7)', '"0000012"'],
    ['DEC2OCT(23)', '"27"'],
    ['DEC2OCT(-256)', '"7777777400"'],
    ['DEC2OCT(18,7)', '"0000022"'],
    ['HEX2BIN("fE")', '"11111110"'],
    ['HEX2BIN("FFFFFFFFFE")', '"1111111110"'],
    ['HEX2BIN("2")', '"10"'],
    ['HEX2BIN("F",6)', '"001111"'],
    ['HEX2DEC("fE")', '254'],
    ['HEX2DEC("FFFFFFFFFE")', '-2'],
    ['HEX2DEC("F000000000")', '-68719476736'],
    ['HEX2OCT("fE")', '"376"'],
    ['HEX2OCT("FFFFFFFFFE")', '"7777777776"'],
    ['HEX2OCT("2")', '"2"'],
    ['HEX2OCT("F",6)', '"000017"'],
    ['OCT2BIN("67")', '"110111"'],
    ['OCT2BIN("7777777776")', '"1111111110"'],
    ['OCT2BIN("7",5)', '"00111"'],
    ['OCT2DEC("67")', '55'],
    ['OCT2DEC("7777777776")', '-2'],
    ['OCT2DEC("7000000000")', '-134217728'],
    ['OCT2HEX("777")', '"1FF"'],
    ['OCT2HEX("7777777776")', '"FFFFFFFFFE"'],
    ['OCT2HEX("7",5)', '"00007"'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });
});

describe('converted and empty arguments', () => {
  test.each([
    // A value with no digits has implied leading zeros only: 0.
    ['BIN2DEC("")', '0'],
    ['BIN2DEC(Z1)', '0'],
    ['HEX2DEC(Z1)', '0'],
    ['OCT2DEC(Z1)', '0'],
    ['BIN2HEX(Z1,2)', '"00"'],
    // The binary parameter has the type number: a logical value is 1 or 0.
    ['BIN2DEC(Z2)', '1'],
    ['BIN2HEX(Z2,2)', '"01"'],
    // An empty digits argument is omitted.
    ['BIN2HEX("1111",)', '"F"'],
    ['DEC2BIN(5,)', '"101"'],
    ['OCT2HEX("17",)', '"F"'],
    // A digits argument converts as a number: "2" is 2, TRUE is 1.
    ['BIN2HEX("1111",Z3)', '"0F"'],
    ['BIN2HEX("1111",Z2)', '"F"'],
    ['DEC2HEX(255,Z3)', '"FF"'],
    // A range where one value is expected gives its implicit intersection: Y2 = 2.
    ['DEC2BIN(Y1:Y3,8)', '"00000010"'],
    ['HEX2DEC(Y1:Y3)', '2'],
    ['OCT2BIN(Y1:Y3,4)', '"0010"'],
    // Text digits and lower-case hexadecimal digits.
    ['HEX2DEC("ff")', '255'],
    ['DEC2BIN(Z3,8)', '"00000010"'],
    // An error argument stops the call.
    ['BIN2DEC(Z5)', '#N/A'],
    ['DEC2HEX(255,Z5)', '#N/A'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula, { cells: SHARED })).toBe(expected);
  });
});

describe('the ranges of the 10-digit two\u2019s complement', () => {
  test.each([
    ['DEC2BIN(511)', '"111111111"'],
    ['DEC2BIN(-512)', '"1000000000"'],
    ['DEC2BIN(-1)', '"1111111111"'],
    ['DEC2OCT(536870911)', '"3777777777"'],
    ['DEC2OCT(-536870912)', '"4000000000"'],
    ['DEC2HEX(549755813887)', '"7FFFFFFFFF"'],
    ['DEC2HEX(-549755813888)', '"8000000000"'],
    ['HEX2DEC("7FFFFFFFFF")', '549755813887'],
    ['HEX2DEC("8000000000")', '-549755813888'],
    ['HEX2DEC("FFFFFFFFFF")', '-1'],
    ['HEX2BIN("1FF")', '"111111111"'],
    ['HEX2BIN("FFFFFFFE00")', '"1000000000"'],
    ['HEX2OCT("1FFFFFFF")', '"3777777777"'],
    ['HEX2OCT("FFE0000000")', '"4000000000"'],
    ['OCT2HEX("4000000000")', '"FFE0000000"'],
    ['OCT2BIN("777")', '"111111111"'],
    ['OCT2BIN("7777777000")', '"1000000000"'],
    ['BIN2DEC(111111111)', '511'],
    ['BIN2DEC("0000000001")', '1'],
    // A digits argument of exactly 10, and one truncated to 10.
    ['DEC2BIN(1,10)', '"0000000001"'],
    ['DEC2BIN(1,10.9)', '"0000000001"'],
    // A negative number ignores a digits argument from 1 to 10 (18.17.7.30, example).
    ['DEC2HEX(-1,1)', '"FFFFFFFFFF"'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });
});

describe('the conditions that the subclauses give as #NUM!', () => {
  test.each([
    // A digit outside the radix.
    'BIN2DEC("12")',
    'BIN2DEC(2)',
    'HEX2DEC("G")',
    'HEX2DEC(" 1")',
    'OCT2DEC("8")',
    'OCT2DEC("18")',
    // More than 10 digits.
    'BIN2DEC("11111111111")',
    'HEX2DEC("FFFFFFFFFFF")',
    'BIN2DEC(10000000000)',
    // A number that is negative or has a fraction has a character that is not a digit.
    'BIN2DEC(-1)',
    'BIN2DEC(1.5)',
    'HEX2DEC(-1)',
    // A value outside the range of the result.
    'DEC2BIN(512)',
    'DEC2BIN(-513)',
    'DEC2OCT(536870912)',
    'DEC2HEX(549755813888)',
    'DEC2HEX(-549755813889)',
    'HEX2BIN("200")',
    'HEX2BIN("FFFFFFFDFF")',
    'HEX2OCT("20000000")',
    'OCT2BIN("1000")',
    'DEC2BIN(1E+300)',
    'DEC2BIN(511.5)',
    'DEC2BIN(-512.5)',
    // A result that needs more digits than the digits argument.
    'DEC2BIN(5,2)',
    'DEC2HEX(255,1)',
    'BIN2HEX("11111111",1)',
    'HEX2OCT("8",1)',
    // A digits argument below 1 or above 10.
    'BIN2HEX("1111",0)',
    'BIN2OCT("111",11)',
    'OCT2HEX("17",0)',
    'DEC2BIN(5,-1)',
    'DEC2BIN(5,1E+300)',
    // An empty cell is 0 digits.
    'DEC2BIN(5,Z1)',
  ])('%s is #NUM!', (formula) => {
    expect(value(formula)).toBe('#NUM!');
  });

  test('ASCII letters where a number is expected are #VALUE!', () => {
    expect(value('DEC2BIN("x")')).toBe('#VALUE!');
    expect(value('DEC2BIN(5,"x")')).toBe('#VALUE!');
  });
});

describe('the modes without evidence are not calculated', () => {
  test.each([
    // The text of a logical value depends on the locale: octal and hexadecimal
    // parameters have the type text.
    ['HEX2DEC(Z2)', 'text-conversion'],
    ['OCT2BIN(Z2,4)', 'text-conversion'],
    // A decimal text with a fraction depends on the locale.
    ['DEC2BIN("1.5")', 'text-conversion'],
    // No subclause truncates or rounds a number with a fraction.
    ['DEC2BIN(5.9)', 'function-not-calculated DEC2BIN'],
    ['DEC2HEX(0.5,4)', 'function-not-calculated DEC2HEX'],
    ['DEC2OCT(-0.5)', 'function-not-calculated DEC2OCT'],
    ['DEC2BIN(-5.5)', 'function-not-calculated DEC2BIN'],
    // A negative number with a digits argument outside 1 to 10: the subclauses do not say
    // whether the argument is still checked.
    ['BIN2HEX(1000000000,0)', 'function-not-calculated BIN2HEX'],
    ['DEC2OCT(-1,11)', 'function-not-calculated DEC2OCT'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula, { cells: SHARED })).toBe(expected);
  });

  test('a call with too many arguments or an empty number is not calculated', () => {
    expect(value('BIN2DEC(1,2)')).toBe('function-not-calculated BIN2DEC');
    expect(value('DEC2BIN(,2)')).toBe('function-not-calculated DEC2BIN');
  });

  test('the built-in table without the connected entries does not calculate them', () => {
    expect(value('BIN2DEC(111)', { functions: null })).toBe('function-not-calculated BIN2DEC');
  });

  test('in an argument that takes several values, a range is an array operation', () => {
    const cells = { A1: '1', A2: '10', A3: '11' };
    expect(value('SUM(BIN2DEC(A1:A3))', { cells })).toBe('outside-subset array-operation');
    expect(value('SUM(BIN2DEC(A2),BIN2DEC(A3))', { cells })).toBe('5');
  });
});

describe('work bounds', () => {
  test('a long text reads at most 11 code units', () => {
    const long = run('HEX2DEC(A1)', { cells: { A1: 'F'.repeat(100_000) } });
    expect(long.value).toBe('#NUM!');
    const short = run('HEX2DEC(A1)', { cells: { A1: 'F' } });
    expect(short.value).toBe('15');
    expect(long.steps - short.steps).toBe(10);
  });

  test('each digit read and written is a step', () => {
    const one = run('DEC2BIN(1)').steps;
    expect(run('DEC2BIN(1,10)').steps - one).toBe(9 + 1);
  });

  test('a run that passes its step cap stops with no result', () => {
    expect(value('DEC2BIN(1,10)', { limits: { maxRunSteps: 5 } })).toBe('limit');
    expect(value('HEX2DEC(A1)', { cells: { A1: 'FFFFFFFFFF' }, limits: { maxRunSteps: 8 } })).toBe(
      'limit'
    );
  });
});
