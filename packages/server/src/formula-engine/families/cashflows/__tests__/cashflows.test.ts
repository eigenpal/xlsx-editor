/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cash flow family against the examples of its subclauses (ECMA-376 Part 1, 18.17.7), at the
// precision that each example states, and against oracles that the tests compute on their own:
// a period-by-period amortization schedule, the recursive definitions of DB and DDB, the formula
// of MIRR, residuals of the solved rates, and inverse pairs. No expected value comes from the
// family itself.
import { describe, expect, test } from 'bun:test';
import { cf, evalCf, GRID, num, numberOf } from './cashflow-eval';

/** The cells of the XIRR and XNPV examples: 2008-01-01, 2008-03-01, 2008-10-30, 2009-02-15, 2009-04-01. */
const DATES = { ...GRID, F10: 39448, G10: 39508, H10: 39751, I10: 39859, J10: 39904 };

describe('the examples of the subclauses', () => {
  // Each example, its stated result, and the decimals that the result states.
  const EXAMPLES: readonly (readonly [string, number, number])[] = [
    ['CUMIPMT(0.09/12,30*12,125000,13,24,0)', -11135.23, 2],
    ['CUMIPMT(0.09/12,30*12,125000,1,1,0)', -937.5, 2],
    ['CUMPRINC(0.09/12,30*12,125000,13,24,0)', -934.11, 2],
    ['CUMPRINC(0.09/12,30*12,125000,1,1,0)', -68.28, 2],
    ['DB(1000000,100000,6,1,7)', 186083.33, 2],
    ['DB(1000000,100000,6,2,7)', 259639.42, 2],
    ['DB(1000000,100000,6,3,7)', 176814.44, 2],
    ['DB(1000000,100000,6,4,7)', 120410.64, 2],
    ['DB(1000000,100000,6,5,7)', 81999.64, 2],
    ['DB(1000000,100000,6,6,7)', 55841.76, 2],
    ['DB(1000000,100000,6,7,7)', 15845.1, 2],
    ['DDB(2400,300,10*365,1)', 1.32, 2],
    ['DDB(2400,300,10*12,1,2)', 40, 2],
    ['DDB(2400,300,10,1,2)', 480, 2],
    ['DDB(2400,300,10,2,1.5)', 306, 2],
    ['DDB(2400,300,10,10)', 22.12, 2],
    ['DOLLARDE(1.02,16)', 1.125, 4],
    ['DOLLARDE(1.1,32)', 1.3125, 4],
    ['DOLLARFR(1.125,16)', 1.02, 2],
    ['DOLLARFR(1.125,32)', 1.04, 2],
    ['DOLLARFR(1.5,3)', 1.15, 2],
    ['EFFECT(0.0525,4)', 0.053543, 6],
    ['FV(0.06/12,10,-200,-500,1)', 2581.4, 2],
    ['FV(0.12/12,12,-1000)', 12682.5, 2],
    ['FV(0.11/12,35,-2000,,1)', 82846.25, 2],
    ['FV(0.06/12,12,-100,-1000,1)', 2301.4, 2],
    ['FVSCHEDULE(1,{0.09,0.11,0.1})', 1.33089, 5],
    ['IPMT(0.1/12,1*3,3,8000)', -22.41, 2],
    ['IPMT(0.1,3,3,8000)', -292.45, 2],
    ['IRR({-70000,12000,15000,18000,21000})', -0.021245, 6],
    ['IRR({-70000,12000,15000,18000,21000,26000})', 0.086631, 6],
    ['IRR({-70000,12000,15000},-0.1)', -0.443507, 6],
    ['ISPMT(0.1/12,1,3*12,8000000)', -64814.81, 2],
    ['ISPMT(0.1,1,3,8000000)', -533333.33, 2],
    ['MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)', 0.126094, 6],
    ['MIRR({-120000,39000,30000,21000},0.1,0.12)', -0.048045, 6],
    ['MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.14)', 0.134759, 6],
    ['NOMINAL(0.053543,4)', 0.0525, 6],
    ['NPER(0.12/12,-100,-1000,10000,1)', 59.67, 2],
    ['NPER(0.12/12,-100,-1000)', -9.58, 2],
    ['NPV(0.1,-10000,3000,4200,6800)', 1188.44, 2],
    ['PMT(0.08/12,10,10000)', -1037.03, 2],
    ['PMT(0.08/12,10,10000,0,1)', -1030.16, 2],
    ['PPMT(0.1/12,1,2*12,2000)', -75.62, 2],
    ['PPMT(0.08,10,10,200000)', -27598.05, 2],
    ['PV(0.08/12,12*20,500,,0)', -59777.15, 2],
    ['RATE(4*12,-200,8000)', 0.007701, 6],
    ['RATE(4*12,-200,8000)*12', 0.092418, 6],
    ['SLN(30000,7500,10)', 2250, 2],
    ['SYD(30000,7500,10,1)', 4090.91, 2],
    ['SYD(30000,7500,10,10)', 409.09, 2],
    ['VDB(2400,300,10*365,0,1)', 1.32, 2],
    ['VDB(2400,300,10*12,0,1)', 40, 2],
    ['VDB(2400,300,10*12,6,18)', 396.31, 2],
    ['XIRR({-10000,2750,4250,3250,2750},F10:J10,0.1)', 0.3734, 4],
    ['XNPV(0.09,{-10000,2750,4250,3250,2750},F10:J10)', 2086.65, 2],
  ];
  for (const [formula, stated, decimals] of EXAMPLES)
    test(formula, () => {
      const value = num(formula, DATES);
      expect(Math.abs(value - stated)).toBeLessThanOrEqual(0.5 * 10 ** -decimals + 1e-12);
    });

  test('every function of the family has an example, except PDURATION and RRI', () => {
    const names = new Set(EXAMPLES.map(([f]) => /^[A-Z]+/.exec(f)![0]));
    expect(names.size).toBe(25);
    expect(cf('PDURATION(0.1,100,200)')).toBe('function-not-calculated PDURATION');
    expect(cf('RRI(1,100,110)')).toBe('function-not-calculated RRI');
  });
});

/** The payment of 18.17.7.263, solved by the test with plain powers. */
function payment(rate: number, n: number, pv: number, fv: number, type: number): number {
  if (rate === 0) return -(pv + fv) / n;
  const g = Math.pow(1 + rate, n);
  return (-(fv + pv * g) * rate) / ((1 + rate * type) * (g - 1));
}

/**
 * A schedule of `n` payments, period by period: the interest and the principal of each payment.
 * With type 0 each payment is at the end of its period. With type 1 each payment is at the start,
 * so the first one holds no interest, and each later one pays the interest of the period before.
 */
function amortize(rate: number, n: number, pv: number, fv: number, type: 0 | 1) {
  const p = payment(rate, n, pv, fv, type);
  const interest: number[] = [];
  let balance = pv;
  for (let k = 1; k <= n; k += 1) {
    const due = type === 1 && k === 1 ? 0 : -balance * rate;
    interest.push(due);
    balance = (type === 1 && k === 1 ? balance : balance * (1 + rate)) + p;
  }
  return { p, interest, principal: interest.map((i) => p - i) };
}

const close = (value: number, expected: number, relative = 1e-12) =>
  expect(Math.abs(value - expected)).toBeLessThanOrEqual(
    relative * Math.max(1, Math.abs(expected))
  );

describe('the annuity functions against an amortization schedule', () => {
  const LOANS: readonly (readonly [number, number, number, number])[] = [
    [0.01, 12, 5000, 0],
    [0.075 / 12, 60, 25000, 0],
    [0.2, 7, 1000, -150],
    [0.003, 30, -4000, 500],
  ];
  for (const [rate, n, pv, fv] of LOANS)
    for (const type of [0, 1] as const)
      test(`rate ${rate}, ${n} periods, pv ${pv}, fv ${fv}, type ${type}`, () => {
        const s = amortize(rate, n, pv, fv, type);
        close(num(`PMT(${rate},${n},${pv},${fv},${type})`), s.p);
        for (const per of [1, 2, Math.ceil(n / 2), n]) {
          close(num(`IPMT(${rate},${per},${n},${pv},${fv},${type})`), s.interest[per - 1]!, 1e-11);
          close(num(`PPMT(${rate},${per},${n},${pv},${fv},${type})`), s.principal[per - 1]!, 1e-11);
        }
        if (fv === 0 && pv > 0)
          for (const [from, to] of [
            [1, n],
            [2, Math.ceil(n / 2)],
            [n, n],
          ] as const) {
            const sum = (list: number[]) => list.slice(from - 1, to).reduce((a, b) => a + b, 0);
            close(num(`CUMIPMT(${rate},${n},${pv},${from},${to},${type})`), sum(s.interest), 1e-11);
            close(
              num(`CUMPRINC(${rate},${n},${pv},${from},${to},${type})`),
              sum(s.principal),
              1e-11
            );
          }
        // The annuity relation holds in each direction.
        close(num(`PV(${rate},${n},${s.p},${fv},${type})`), pv, 1e-11);
        close(num(`FV(${rate},${n},${s.p},${pv},${type})`), fv, 1e-9);
        close(num(`NPER(${rate},${s.p},${pv},${fv},${type})`), n, 1e-11);
        close(num(`RATE(${n},${s.p},${pv},${fv},${type})`), rate, 1e-11);
      });

  test('FV compounds period by period', () => {
    let balance = 250;
    for (let k = 0; k < 9; k += 1) balance = balance * 1.04 + 30;
    close(num('FV(0.04,9,-30,-250)'), balance);
    let early = 250;
    for (let k = 0; k < 9; k += 1) early = (early + 30) * 1.04;
    close(num('FV(0.04,9,-30,-250,1)'), early);
  });

  test('rate 0 is the plain sum of 18.17.7.263', () => {
    expect(num('PV(0,10,-25,-50)')).toBe(300);
    expect(num('FV(0,10,-25,-50)')).toBe(300);
    expect(num('PMT(0,10,-300,50)')).toBe(25);
    expect(num('NPER(0,-25,300,-50)')).toBe(10);
    expect(num('IPMT(0,3,10,-300)')).toBe(0);
  });

  test('a small rate keeps its digits', () => {
    // pmt = -pv/n - pv*rate*(n+1)/(2n) to the first order in rate.
    const rate = 1e-12;
    const series = -100000 / 360 - (100000 * rate * 361) / 720;
    close(num(`PMT(${rate},360,100000)`), series, 1e-14);
    close(num('FV(1E-15,10,-1)'), 10 + 45e-15, 1e-15);
    close(num('EFFECT(1E-10,12)'), 1e-10 + (11 / 24) * 1e-20, 1e-12);
    close(num('NOMINAL(1E-10,12)'), 1e-10 - (11 / 24) * 1e-20, 1e-12);
  });

  test('a period count from a file is never a loop bound, and an overflow is #NUM!', () => {
    // The growth factor overflows, but the payments total -100000000 and
    // the repaid principal totals -1000 at binary64 precision.
    expect(num('CUMIPMT(0.0001,1E9,1000,1,1E9,0)')).toBe(-99999000);
    expect(cf('CUMIPMT(2,1E9,1E308,1,1E9,0)')).toBe('#NUM!');
    for (const formula of [
      'CUMIPMT(1E-7,1E9,1000,1,1E9,0)',
      'CUMPRINC(1E-7,1E9,1000,5E8,1E9,1)',
      'DB(1000000,1,1E9,1E9,12)',
      'DDB(1000000,1,1E9,5E8)',
      'VDB(1000000,1,1E9,0,1E9,2,TRUE)',
      'IPMT(1E-7,1E9,1E9,1000)',
    ]) {
      const run = evalCf(formula);
      expect([formula, Number.isFinite(numberOf(run))]).toEqual([formula, true]);
      expect(run.steps).toBeLessThan(20);
    }
  });

  test('ISPMT holds pv*rate*(per/nper - 1) at each period', () => {
    for (let per = 0; per <= 6; per += 1)
      close(num(`ISPMT(0.07,${per},6,-1200)`), -1200 * 0.07 * (per / 6 - 1));
  });
});

/** DB by the recursive definition of 18.17.7.80. */
function dbOracle(cost: number, salvage: number, life: number, period: number, month: number) {
  const rate = Math.round((1 - Math.pow(salvage / cost, 1 / life)) * 1000) / 1000;
  let prior = 0;
  let value = 0;
  for (let p = 1; p <= period; p += 1) {
    if (p === 1) value = (cost * rate * month) / 12;
    else if (p === life + 1) value = ((cost - prior) * rate * (12 - month)) / 12;
    else value = (cost - prior) * rate;
    prior += value;
  }
  return value;
}

/** DDB by the recursive definition of 18.17.7.83. */
function ddbOracle(cost: number, salvage: number, life: number, period: number, factor: number) {
  let prior = 0;
  let value = 0;
  for (let p = 1; p <= period; p += 1) {
    value = Math.min(((cost - prior) * factor) / life, cost - salvage - prior);
    prior += value;
  }
  return value;
}

describe('the depreciation functions against their recursive definitions', () => {
  test('DB', () => {
    for (const [cost, salvage, life, month] of [
      [1000000, 100000, 6, 7],
      [50000, 2000, 9, 12],
      [8000, 0, 4, 3],
      [7777, 7000, 5, 1],
    ] as const)
      for (let p = 1; p <= life + 1; p += 1)
        close(
          num(`DB(${cost},${salvage},${life},${p},${month})`),
          dbOracle(cost, salvage, life, p, month)
        );
  });

  test('DDB', () => {
    for (const [cost, salvage, life, factor] of [
      [2400, 300, 10, 2],
      [2400, 300, 10, 1.5],
      [10000, 0, 6, 3],
      [5000, 4000, 8, 2],
      [900, 100, 3, 4],
    ] as const)
      for (let p = 1; p <= life; p += 1)
        close(
          num(`DDB(${cost},${salvage},${life},${p},${factor})`),
          ddbOracle(cost, salvage, life, p, factor)
        );
  });

  test('VDB without the switch is the sum of DDB periods', () => {
    for (const [cost, salvage, life, factor] of [
      [2400, 300, 10, 2],
      [10000, 500, 6, 1.5],
      [900, 100, 3, 4],
    ] as const)
      for (let start = 0; start <= life; start += 1)
        // End period 0 is open (the record gives 0, the subclause #NUM!).
        for (let end = Math.max(start, 1); end <= life; end += 1) {
          let sum = 0;
          for (let p = start + 1; p <= end; p += 1)
            sum += ddbOracle(cost, salvage, life, p, factor);
          close(num(`VDB(${cost},${salvage},${life},${start},${end},${factor},TRUE)`), sum, 1e-11);
        }
  });

  test('VDB with the switch allowed, before the switch can start', () => {
    // 1000 over 10 periods at factor 2: DDB 200, 160, 128 against (1000-100)/10 = 90 and the
    // remaining book value over the remaining periods (100, 87.5, 77.1).
    for (const end of [1, 2, 3]) close(num(`VDB(1000,100,10,0,${end})`), [200, 360, 488][end - 1]!);
  });

  test('SLN and SYD', () => {
    expect(num('SLN(1000,100,4)')).toBe(225);
    let total = 0;
    for (let per = 1; per <= 5; per += 1) total += num(`SYD(1600,100,5,${per})`);
    close(total, 1500);
    expect(num('SYD(1600,100,5,1)')).toBe(500);
  });
});

/** NPV of `values` at `rate`, the first value one period away (18.17.7.236). */
const npv = (rate: number, values: readonly number[]) =>
  values.reduce((sum, v, i) => sum + v / Math.pow(1 + rate, i + 1), 0);

describe('the list functions against their formulas', () => {
  test('NPV', () => {
    close(num('NPV(0.08,{-500,200},300,{400;100})'), npv(0.08, [-500, 200, 300, 400, 100]));
    close(num('NPV(0.05,A1:A5)'), npv(0.05, [1, 3, 5, 7, 9]));
    close(num('NPV(0.05,A8:E8)'), npv(0.05, [1, 3, 5, 7, 9]));
  });

  test('IRR solves NPV for zero', () => {
    for (const values of [
      [-1000, 300, 400, 500],
      [-5, 1, 1, 1, 1, 1, 1],
      [0, -200, 50, 60, 70, 80],
      [-100, 0, 0, 0, 200],
    ]) {
      const r = num(`IRR({${values.join(',')}})`);
      close(npv(r, values.slice(1)) + values[0]!, 0, 1e-10);
    }
  });

  test('MIRR is the formula of its subclause', () => {
    const values = [-1000, -500, 700, 900, 400];
    const positive = values.map((v) => Math.max(v, 0));
    const negative = values.map((v) => Math.min(v, 0));
    const n = values.length;
    const expected =
      Math.pow(
        (-npv(0.15, positive) * Math.pow(1.15, n)) / (npv(0.06, negative) * 1.06),
        1 / (n - 1)
      ) - 1;
    close(num(`MIRR({${values.join(',')}},0.06,0.15)`), expected);
  });

  test('FVSCHEDULE multiplies each rate', () => {
    close(num('FVSCHEDULE(200,{0.05,-0.02,0.1})'), 200 * 1.05 * 0.98 * 1.1);
    expect(num('FVSCHEDULE(200,0.25)')).toBe(250);
  });

  test('XIRR solves XNPV for zero, and the guess does not change the rate', () => {
    const rate = num('XIRR({-10000,2750,4250,3250,2750},F10:J10)', DATES);
    for (const guess of [-0.5, 0, 0.1, 2, 10])
      close(num(`XIRR({-10000,2750,4250,3250,2750},F10:J10,${guess})`, DATES), rate, 1e-13);
    const residual = num(`XNPV(${rate},{-10000,2750,4250,3250,2750},F10:J10)`, DATES);
    expect(Math.abs(residual)).toBeLessThan(1e-8);
    // XNPV by its formula.
    const days = [39448, 39508, 39751, 39859, 39904];
    const flows = [-10000, 2750, 4250, 3250, 2750];
    const expected = flows.reduce(
      (s, p, i) => s + p / Math.pow(1.09, (days[i]! - days[0]!) / 365),
      0
    );
    close(num('XNPV(0.09,{-10000,2750,4250,3250,2750},F10:J10)', DATES), expected);
  });

  test('XIRR merges values of one date and takes later dates in any order', () => {
    close(num('XIRR({-100,50,60},{38718,39083,39083})'), 0.1, 1e-14);
    const ordered = num('XIRR({-100,30,90},{38718,38900,39083})');
    close(num('XIRR({-100,90,30},{38718,39083,38900})'), ordered, 1e-14);
  });

  test('the inverse pairs', () => {
    close(num('NOMINAL(EFFECT(0.0725,12),12)'), 0.0725);
    close(num('DOLLARFR(DOLLARDE(3.07,16),16)'), 3.07);
    close(num('DOLLARDE(DOLLARFR(2.375,8),8)'), 2.375);
    close(num('PV(0.06,10,0,-FV(0.06,10,0,-500))'), 500);
  });
});
