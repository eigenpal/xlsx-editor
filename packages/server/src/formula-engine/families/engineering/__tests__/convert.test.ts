/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CONVERT (ECMA-376 Part 1, 18.17.7.48), through the connected function table. Each exact
// expectation is the double nearest to the rational value of the conversion, computed with exact
// fractions apart from the code under test. A conversion by a factor rounds once, so it compares
// exactly. A temperature adds an offset that is not an exact double (273.15), so it compares
// within 1e-15 relative.
import { describe, expect, test } from 'bun:test';
import { expectClose, numberOf, run, SHARED, value } from './engineering-eval';

describe('the stated examples and the exact multiples of a yard', () => {
  test.each([
    ['CONVERT(1,"in","cm")', 2.54],
    ['CONVERT(10,"ozm","g")', 283.4951521],
    ['CONVERT(1000,"ozm","kg")', 28.34951521],
    ['CONVERT(1,"yd","mm")', 914.4],
    ['CONVERT(1,"yd","cm")', 91.44],
    ['CONVERT(1,"yd","m")', 0.9144],
    ['CONVERT(1,"yd","km")', 0.0009144],
    ['CONVERT(1,"mi","Nmi")', 0.8689762419006479],
    ['CONVERT(1,"day","sec")', 86400],
    ['CONVERT(1,"m","ft")', 3.2808398950131235],
    // A blank, a logical value, digit text and a range where one number is expected.
    ['CONVERT(Z1,"in","cm")', 0],
    ['CONVERT(Z2,"in","cm")', 2.54],
    ['CONVERT(Z3,"in","cm")', 5.08],
    ['CONVERT(Y1:Y3,"in","cm")', 5.08],
  ])('%s is %d', (formula, expected) => {
    expect(numberOf(formula, { cells: SHARED })).toBe(expected);
  });

  test.each([
    ['CONVERT(0,"K","C")', -273.15],
    ['CONVERT(0,"C","F")', 32],
    ['CONVERT(100,"C","K")', 373.15],
    ['CONVERT(37,"cel","fah")', 98.6],
    ['CONVERT(98.6,"F","C")', 37],
    ['CONVERT(300,"kel","F")', 80.33],
    ['CONVERT(1,"mK","K")', 0.001],
    ['CONVERT(0,"F","K")', 255.3722222222222],
    ['CONVERT(-459.67,"F","K")', 0],
    ['CONVERT(-273.15,"C","K")', 0],
    ['CONVERT(32,"F","C")', 0],
  ])('%s is %d', (formula, expected) => {
    expectClose(numberOf(formula), expected, 1e-15);
  });
});

describe('avoirdupois units', () => {
  test('a pound is 16 ounces exactly, in both directions', () => {
    expect(numberOf('CONVERT(1,"lbm","ozm")')).toBe(16);
    expect(numberOf('CONVERT(16,"ozm","lbm")')).toBe(1);
    expect(numberOf('CONVERT(CONVERT(0.1,"lbm","ozm"),"ozm","lbm")')).toBe(0.1);
    expect(numberOf('CONVERT(2.5,"lbm","lbm")')).toBe(2.5);
  });

  test.each(['CONVERT(1,"lbm","kg")', 'CONVERT(1,"g","lbm")', 'CONVERT(1,"lbm","sg")'])(
    '%s is not calculated: the example of an ounce and the international pound disagree',
    (formula) => {
      expect(value(formula)).toBe('function-not-calculated CONVERT');
    }
  );
});

describe('results near the ends of the number range', () => {
  test.each([
    // The product with the numerator alone is past the largest double.
    ['CONVERT(1E+308,"ft","m")', 3.048e307],
    ['CONVERT(-1E+308,"in","m")', -2.54e306],
    ['CONVERT(1E+308,"F","C")', 5.555555555555556e307],
    // The least double: 12 of its units, and a result that rounds to one unit.
    ['CONVERT(4.9406564584124654E-324,"ft","in")', 12 * Number.MIN_VALUE],
    ['CONVERT(9.8813129168249309E-324,"ml","l")', 0],
    ['CONVERT(1E-320,"km","m")', 9.99988671826683e-318],
  ])('%s is %d', (formula, expected) => {
    expect(numberOf(formula)).toBe(expected);
  });

  test('a result past the largest double is #NUM! (18.17.5.4)', () => {
    expect(value('CONVERT(1E+308,"m","ft")')).toBe('#NUM!');
    expect(value('CONVERT(1.7E+308,"C","F")')).toBe('#NUM!');
  });
});

describe('prefixes and units by their definition or a stated factor', () => {
  test.each([
    ['CONVERT(1,"km","m")', 1000],
    ['CONVERT(1,"ml","l")', 0.001],
    ['CONVERT(1,"lt","ml")', 1000],
    ['CONVERT(1,"kWh","J")', 3600000],
    ['CONVERT(1,"kwh","Wh")', 1000],
    ['CONVERT(1,"Pica","in")', 0.013888888888888888],
    ['CONVERT(1,"Pica","mm")', 0.3527777777777778],
    ['CONVERT(1,"hr","mn")', 60],
    ['CONVERT(1,"ft","in")', 12],
    ['CONVERT(2.5,"mi","km")', 4.02336],
    ['CONVERT(1,"ang","m")', 1e-10],
    ['CONVERT(1,"e","J")', 1e-7],
    ['CONVERT(2,"dyn","N")', 0.00002],
    ['CONVERT(1,"ga","T")', 0.0001],
    ['CONVERT(1,"MP","p")', 1000000],
    ['CONVERT(1,"Gg","kg")', 1000000],
    ['CONVERT(1,"usec","sec")', 0.000001],
    ['CONVERT(1,"Em","am")', 1e36],
    ['CONVERT(-3,"m","m")', -3],
  ])('%s is %d', (formula, expected) => {
    expect(numberOf(formula)).toBe(expected);
  });
});

describe('the conditions that the subclause gives as #N/A', () => {
  test.each([
    // Two categories.
    'CONVERT(1,"m","kg")',
    'CONVERT(1,"atm","m")',
    // A string outside the tables. Unit names are case-sensitive.
    'CONVERT(1,"nope","m")',
    'CONVERT(1,"M","cm")',
    'CONVERT(1,"IN","cm")',
    'CONVERT(1,"Pa","p")',
    'CONVERT(1,"s","sec")',
    'CONVERT(1,"mph","m")',
    'CONVERT(1,"m2","m")',
    // A prefix on a unit that takes none.
    'CONVERT(1,"kin","m")',
    'CONVERT(1,"kft","m")',
    'CONVERT(1,"kF","C")',
    // An empty cell is "", and a number is its digits: neither is a unit.
    'CONVERT(1,"in",Z1)',
    'CONVERT(1,Y1:Y3,"cm")',
  ])('%s is #N/A', (formula) => {
    expect(value(formula, { cells: SHARED })).toBe('#N/A');
  });

  test('other stops', () => {
    expect(value('CONVERT("x","in","cm")')).toBe('#VALUE!');
    expect(value('CONVERT(Z5,"in","cm")', { cells: SHARED })).toBe('#N/A');
    expect(value('CONVERT(1,"in",Z2)', { cells: SHARED })).toBe('text-conversion');
    expect(value('CONVERT(1,"in")')).toBe('function-not-calculated CONVERT');
    expect(value('CONVERT(1E+308,"km","mm")')).toBe('#NUM!');
  });
});

describe('the units without evidence are not calculated', () => {
  test.each([
    // The name of the unit alone does not fix its factor.
    'CONVERT(1,"atm","p")',
    'CONVERT(1,"mmHg","p")',
    'CONVERT(1,"BTU","J")',
    'CONVERT(1,"cal","J")',
    'CONVERT(1,"eV","J")',
    'CONVERT(1,"hp","W")',
    'CONVERT(1,"lbf","N")',
    'CONVERT(1,"u","g")',
    'CONVERT(1,"yr","day")',
    'CONVERT(1,"gal","l")',
    'CONVERT(1,"US_pt","l")',
    // A prefix on a unit where the subclause does not settle it.
    'CONVERT(1,"mC","K")',
    'CONVERT(1,"kcal","J")',
    'CONVERT(1,"khr","sec")',
    'CONVERT(1,"matm","atm")',
    'CONVERT(1,"kat","at")',
    'CONVERT(1,"kmmHg","mmHg")',
    'CONVERT(1,"khp","W")',
    'CONVERT(1,"kml","l")',
    'CONVERT(1,"kmetric_cup","l")',
    // "hp" is a horsepower, and also a pascal with the prefix "h".
    'CONVERT(1,"hp","p")',
    'CONVERT(1,"kP","hp")',
  ])('%s', (formula) => {
    expect(value(formula)).toBe('function-not-calculated CONVERT');
  });
});

describe('work bounds', () => {
  test('each code unit of a unit is a step', () => {
    const short = run('CONVERT(1,"m","m")').steps;
    const long = run('CONVERT(1,A1,"m")', { cells: { A1: 'm'.repeat(1000) } }).steps;
    expect(long - short).toBeGreaterThanOrEqual(999);
  });

  test('a run that passes its step cap stops with no result', () => {
    const cells = { A1: 'm'.repeat(1000) };
    expect(value('CONVERT(1,A1,"m")', { cells, limits: { maxRunSteps: 100 } })).toBe('limit');
  });
});
