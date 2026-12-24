/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The modes of the cash flow family: truncation, errors that the subclauses state, errors that
// only the committed cases give, the open modes and their gaps, value rules of the lists,
// argument errors and unsupported inputs, and the step cap. Each expected value is counted by hand
// or follows the rule that the comment names.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { cf, evalCf, GRID, num, numberOf } from './cashflow-eval';

/** The text of an open call. */
const opened = (name: string, gap: string) => `function-not-calculated ${name} (${name} ${gap})`;

describe('truncation and timing', () => {
  test('type is truncated to 0 or 1 (each annuity subclause); TRUE is 1', () => {
    expect(num('PMT(0.1,1,-100,0,1.9)')).toBe(100);
    expect(num('PMT(0.1,1,-100,0,-0.5)')).toBeCloseTo(110, 12);
    expect(num('PMT(0.1,1,-100,0,TRUE)')).toBe(100);
    expect(num('CUMIPMT(0.1,2,100,1,2,1.5)')).toBeCloseTo(-4.761904761904762, 12);
  });

  test('another type is open: #NUM! in the subclause, a value in the record', () => {
    for (const name of ['FV', 'PV', 'PMT', 'NPER'])
      expect(cf(`${name}(0.1,2,-100,0,-1)`)).toBe(opened(name, 'type'));
    expect(cf('IPMT(0.1,1,2,100,0,3)')).toBe(opened('IPMT', 'type'));
    expect(cf('PPMT(0.1,1,2,100,0,3)')).toBe(opened('PPMT', 'type'));
    expect(cf('RATE(2,0,-100,121,2)')).toBe(opened('RATE', 'type'));
    expect(cf('CUMPRINC(0.1,2,100,1,2,-1)')).toBe(opened('CUMPRINC', 'type'));
  });

  test('FV and the cumulative functions truncate nper; PV and PMT do not', () => {
    expect(num('FV(0.1,2.7,0,-100)')).toBeCloseTo(121, 10);
    expect(num('CUMPRINC(0.1,2.9,100,1,2,0)')).toBeCloseTo(-100, 10);
    expect(num('PV(0.1,1.5,0,-100)')).toBeCloseTo(100 / Math.pow(1.1, 1.5), 10);
    expect(num('PMT(0.1,0.5,-100)')).toBeCloseTo(
      (100 * Math.pow(1.1, 0.5) * 0.1) / (Math.pow(1.1, 0.5) - 1),
      9
    );
  });

  test('EFFECT, NOMINAL, DOLLARDE and DOLLARFR truncate their whole arguments', () => {
    expect(num('EFFECT(0.1,4.99)')).toBeCloseTo(Math.pow(1.025, 4) - 1, 14);
    expect(num('NOMINAL(0.1025,2.5)')).toBeCloseTo(0.1, 14);
    expect(num('DOLLARDE(1.02,16.99)')).toBeCloseTo(1.125, 14);
    expect(num('DOLLARFR(1.125,16.99)')).toBeCloseTo(1.02, 14);
  });
});

describe('errors', () => {
  test('stated by the subclauses, with no conflicting record', () => {
    // DB: an argument below 0 (18.17.7.80). DDB and VDB: a salvage below 0.
    expect(cf('DB(1000,100,5,-1)')).toBe('#NUM!');
    expect(cf('DB(1000,-100,5,1)')).toBe('#NUM!');
    expect(cf('DDB(1000,-100,5,1)')).toBe('#NUM!');
    expect(cf('VDB(1000,-100,5,0,1)')).toBe('#NUM!');
    expect(cf('VDB(1000,100,5,-1,1)')).toBe('#NUM!');
    // XNPV and XIRR: a date outside both date systems.
    expect(cf('XNPV(0.1,{-100,110},{2958466,2958500})')).toBe('#NUM!');
    expect(cf('XIRR({-100,110},{3000000,3000365})')).toBe('#NUM!');
    expect(cf('XNPV(0.1,{-100,110},{-700000,-699000})')).toBe('#NUM!');
  });

  test('given by the record where the subclause is silent', () => {
    expect(cf('IPMT(0.1,0,2,100)')).toBe('#VALUE!');
    expect(cf('PPMT(0.1,3,2,100)')).toBe('#VALUE!');
    expect(cf('CUMIPMT(0.1,2,100,1,3,0)')).toBe('#VALUE!');
    expect(cf('DB(1000,100,0,1)')).toBe('#VALUE!');
    expect(cf('DB(1000,100,5,0)')).toBe('#VALUE!');
    expect(cf('DB(50,100,5,1)')).toBe('#VALUE!');
    expect(cf('DDB(50,100,5,1)')).toBe('#VALUE!');
    expect(cf('DDB(1000,100,5,6)')).toBe('#VALUE!');
    expect(cf('SLN(1000,100,0)')).toBe('#DIV/0!');
    expect(cf('SYD(1000,100,0,1)')).toBe('#NUM!');
    expect(cf('RATE(0,-10,100)')).toBe('#VALUE!');
    expect(cf('NPER(0,0,100)')).toBe('#NUM!');
    expect(cf('NPV(-1,5)')).toBe('#NUM!');
    expect(cf('ISPMT(0.1,1,0,100)')).toBe('#NUM!');
  });

  test('a subclause error and a record error together have no known order: open', () => {
    // A cost below 0 (#NUM!, 18.17.7.80) is also below the salvage (#VALUE!, the record).
    expect(cf('DB(-10,0,5,1)')).toBe(opened('DB', 'error-order'));
    expect(cf('DDB(1000,-1,5,6)')).toBe(opened('DDB', 'error-order'));
  });

  test('argument errors and unsupported inputs stop the call', () => {
    const cells: Record<string, MemoryCell> = {
      ...GRID,
      K1: { f: 'NOW()' },
      K2: { error: '#DIV/0!' },
    };
    expect(cf('PMT(K2,10,100)', cells)).toBe('#DIV/0!');
    expect(cf('PMT(K1,10,100)', cells)).toBe('input-not-calculated K1');
    // The first unsupported argument comes before an earlier error.
    expect(cf('PMT(K2,K1,100)', cells)).toBe('input-not-calculated K1');
    expect(cf('NPV(0.1,1,K1)', cells)).toBe('input-not-calculated K1');
    expect(cf('IRR({-1,2},K2)', cells)).toBe('#DIV/0!');
    expect(cf('IRR(K1:K2)', cells)).toBe('input-not-calculated K1');
    expect(cf('XIRR({-100,110},{38718,39083},K2)', cells)).toBe('#DIV/0!');
    expect(cf('XNPV(K2,{-100,110},{38718,39083})', cells)).toBe('#DIV/0!');
  });

  test('argument counts and empty arguments', () => {
    expect(cf('PMT(0.1,2)')).toBe('function-not-calculated PMT');
    expect(cf('PMT(0.1,,100)')).toBe('function-not-calculated PMT');
    expect(cf('DDB(1000,100,5,1,)')).toBe('function-not-calculated DDB');
    expect(num('IPMT(0.1,1,1,100,,)')).toBeCloseTo(-10, 12);
    expect(num('IRR({-100,110},)')).toBeCloseTo(0.1, 12);
    expect(num('VDB(1000,100,5,0,1,2,)')).toBe(400);
    expect(cf('DB(1000,100,1,1,)')).toBe(opened('DB', 'month'));
    expect(cf('VDB(1000,100,5,0,1,)')).toBe(opened('VDB', 'factor'));
  });
});

describe('open modes', () => {
  const CASES: readonly (readonly [string, string])[] = [
    ['IPMT(0.1,1.5,3,100)', 'partial-period'],
    ['CUMIPMT(0.1,4,100,1.5,3,0)', 'partial-period'],
    ['CUMIPMT(-0.1,4,100,1,3,0)', 'domain'],
    ['CUMIPMT(0.1,4,100,3,2,0)', 'period-order'],
    ['DB(1000,100,5.5,1)', 'partial-period'],
    ['DB(1000,100,5,1,6.5)', 'month'],
    ['DB(1000,100,5,7,6)', 'period-range'],
    ['DB(0,0,5,1)', 'cost'],
    ['DDB(1000,100,5,1.5)', 'partial-period'],
    ['DDB(0,0,5,1)', 'cost'],
    ['DDB(1000,100,-5,1)', 'domain'],
    ['DDB(1000,100,5,1,-2)', 'factor'],
    ['VDB(1000,100,5,0,5)', 'switch'],
    ['VDB(1000,100,5,0.5,1)', 'partial-period'],
    ['VDB(1000,100,5.5,0,1)', 'partial-period'],
    ['VDB(50,100,5,0,1)', 'cost'],
    ['VDB(1000,100,5,0,6)', 'period-order'],
    ['DOLLARDE(-1.02,16)', 'fraction'],
    ['DOLLARFR(1.125,0.5)', 'fraction'],
    ['DOLLARFR(1.125,-16)', 'fraction'],
    ['DOLLARFR(1.5,10)', 'fraction'],
    ['DOLLARFR(1.5,100)', 'fraction'],
    ['DOLLARDE(1.05,10.9)', 'fraction'],
    ['DOLLARDE(1.05,1E22)', 'fraction'],
    ['EFFECT(-0.1,4)', 'domain'],
    ['NOMINAL(0.1,0)', 'domain'],
    ['RATE(-2,0,-100,121)', 'domain'],
    ['RATE(2,0,-100,121,0,-1)', 'no-convergence'],
    ['RATE(10,10,10,10)', 'no-convergence'],
    ['IRR({-100,250,-160})', 'multiple-roots'],
    ['IRR({-100,110},-2)', 'no-convergence'],
    ['IRR({1,2,3})', 'sign-change'],
    ['IRR({-1,#N/A,2})', 'list-value'],
    ['MIRR({-1,#N/A,2},0.1,0.1)', 'list-value'],
    ['MIRR({0,0},0.1,0.1)', 'sign-change'],
    ['NPV(0.1,"x")', 'list-value'],
    ['NPV(0.1,#N/A)', 'list-value'],
    ['NPV(0.1,{TRUE})', 'list-value'],
    ['NPV(0.1,{1,#N/A})', 'list-value'],
    ['FVSCHEDULE(1,{TRUE})', 'list-value'],
    ['FVSCHEDULE(1,{0.1,#N/A})', 'list-value'],
    ['FVSCHEDULE(1,"0.1")', 'list-value'],
    ['XNPV(0.1,{-100,"x"},{38718,39083})', 'list-value'],
    ['XNPV(0.1,{-100,110},{38718,TRUE})', 'list-value'],
    ['XNPV(-0.5,{-100,110},{38718,39083})', 'domain'],
    ['XNPV(0.1,{-100,110},{39083,38718})', 'date-order'],
    ['XNPV(0.1,{-100,110},{-10,300})', 'date-range'],
    ['XNPV(0.1,{-100,110},{2957000,2958000})', 'date-range'],
    ['XIRR({-100,110},{38718})', 'count-mismatch'],
    ['XIRR({-100,250,-160},{38718,39083,39448})', 'multiple-roots'],
    ['XIRR({-100,110},{38718,39083},{0.1,0.2})', 'guess-shape'],
    // Open before #NUM!: no evidence orders them.
    ['XNPV(0,{-100,110},{2958466,2958500})', 'domain'],
    ['XIRR({100,110},{3000000,3000365})', 'sign-change'],
  ];
  for (const [formula, gap] of CASES)
    test(formula, () => expect(cf(formula)).toBe(opened(/^[A-Z]+/.exec(formula)![0], gap)));
});

describe('a rate with several solutions (18.17.7.270)', () => {
  test('the guess of RATE selects one, and IRR refuses', () => {
    // 100 x^2 - 230 x + 132 is zero for a growth factor of 1.1 and of 1.2.
    expect(num('RATE(2,-230,100,362)')).toBeCloseTo(0.1, 12);
    expect(num('RATE(2,-230,100,362,0,0.5)')).toBeCloseTo(0.2, 12);
    expect(cf('IRR({100,-230,132})')).toBe(opened('IRR', 'multiple-roots'));
  });

  test('a fraction near a power of ten keeps its one reading', () => {
    expect(num('DOLLARFR(1.5,8)')).toBeCloseTo(1.4, 14);
    expect(num('DOLLARFR(1.5,12)')).toBeCloseTo(1.06, 14);
    expect(num('DOLLARFR(1.5,1)')).toBe(1.5);
  });
});

describe('the values of lists', () => {
  test('NPV includes a written logical value and a written number text, and skips texts and empty cells of a reference', () => {
    expect(num('NPV(0.1,TRUE)')).toBeCloseTo(1 / 1.1, 14);
    expect(num('NPV(0.1,"2")')).toBeCloseTo(2 / 1.1, 14);
    // A skipped value takes no period.
    expect(num('NPV(0.1,{"x",1})')).toBeCloseTo(1 / 1.1, 14);
    expect(num('NPV(0.1,B1:B5,A1)')).toBeCloseTo(1 / 1.1, 14);
    expect(num('NPV(0.1,A1:A7)')).toBeCloseTo(num('NPV(0.1,1,3,5,7,9)'), 14);
  });

  test('IRR and MIRR skip texts, logical values and empty cells', () => {
    const cells: Record<string, MemoryCell> = { ...GRID, K1: -100, K2: 'note', K3: true, K5: 110 };
    expect(num('IRR(K1:K5)', cells)).toBeCloseTo(0.1, 12);
    expect(num('MIRR(K1:K5,0.1,0.1)', cells)).toBeCloseTo(0.1, 12);
  });

  test('FVSCHEDULE takes an empty cell as no interest', () => {
    const cells: Record<string, MemoryCell> = { ...GRID, K1: 0.5, K3: 0.5 };
    expect(num('FVSCHEDULE(1,K1:K3)', cells)).toBe(2.25);
  });

  test('XNPV and XIRR need a number in every cell of values and dates', () => {
    const cells: Record<string, MemoryCell> = { ...GRID, K1: -100, K2: 110, L1: 38718 };
    expect(cf('XNPV(0.1,K1:K2,L1:L2)', cells)).toBe(opened('XNPV', 'list-value'));
    expect(num('XNPV(0.1,K1:K2,{38718,39083})', cells)).toBeCloseTo(0, 12);
  });

  test('XNPV ignores the time of a date', () => {
    expect(num('XNPV(0.1,{-100,121},{38718.9,39448.2})')).toBeCloseTo(
      num('XNPV(0.1,{-100,121},{38718,39448})'),
      14
    );
  });

  test('a guess of XIRR: one cell is read, several cells are #VALUE! (the record)', () => {
    expect(num('XIRR({-100,110},{38718,39083},Y2)')).toBeCloseTo(0.1, 14);
    expect(cf('XIRR({-100,110},{38718,39083},Y1:Y3)')).toBe('#VALUE!');
    expect(cf('XIRR({-100,110},{38718,39083},Z4)')).toBe('#VALUE!');
  });
});

describe('work and the step cap', () => {
  test('IRR counts each value of each iteration', () => {
    const small = evalCf('IRR({-100,30,40,50})');
    const large = evalCf('IRR({-100,30,40,50,0,0,0,0})');
    expect(Number.isFinite(numberOf(small))).toBe(true);
    // Four more values, read once and then visited in each iteration.
    expect(large.steps - small.steps).toBeGreaterThan(8);
  });

  test('a run past the step cap stops with the cap', () => {
    expect(evalCf('IRR({-100,30,40,50})', GRID, { limits: { maxRunSteps: 10 } }).text).toBe(
      'limit'
    );
    expect(evalCf('RATE(48,-200,8000)', GRID, { limits: { maxRunSteps: 2 } }).text).toBe('limit');
    expect(
      evalCf('XIRR({-100,110},{38718,39083})', GRID, { limits: { maxRunSteps: 8 } }).text
    ).toBe('limit');
    expect(evalCf('NPV(0.1,A1:A5)', GRID, { limits: { maxRunSteps: 3 } }).text).toBe('limit');
  });

  test('a written text counts its code units', () => {
    const short = evalCf('PMT("0.1",1,-100)');
    const long = evalCf('PMT("     0.1",1,-100)');
    expect(long.steps - short.steps).toBe(5);
    expect(long.text).toBe(short.text);
  });
});
