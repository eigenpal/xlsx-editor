/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7, 18.17.4.1 and 18.3.1.40 (x:f, CT_CellFormula).
import { test, expect } from 'bun:test';
import { checkEntered } from './check-entered';
import { check, refuse, session, workbook } from './writer-functions';

test('a checked forecast persists its spelling, value and timeline through undo, redo and save', () => {
  for (const [entry, answer] of [
    ['FORECAST.ETS(8,Inputs!C2:C7,{2;3;4;5;6;7})', 17],
    ['FORECAST.ETS.CONFINT(5,{2;4;6;8},{1;2;3;4},,0)', 0],
    ['FORECAST.ETS.SEASONALITY({3;8;3;8},{1;2;3;4})', 2],
    ['FORECAST.ETS.STAT({3;8;3;8},{2;4;6;8},8)', 2],
  ] as const)
    checkEntered(entry.replace('FORECAST.ETS', 'forecast.ets'), '_xlfn.' + entry, answer);
});
test('changing a timestamp invalidates the calculation even when all observed amounts stay constant', () => {
  const s = session(workbook('FORECAST.ETS.STAT({3;8;3;8},Inputs!C2:C5,8)'));
  try {
    const verify = (value: number) => {
      expect(s.run().result.complete).toBe(true);
      expect(s.read()).toEqual({ kind: 'number', value });
    };
    verify(2);
    s.edit('C3', { type: 'number', value: 6 }, 'Inputs');
    s.edit('C4', { type: 'number', value: 7 }, 'Inputs');
    s.edit('C5', { type: 'number', value: 8 }, 'Inputs');
    verify(1);
    s.undo();
    s.undo();
    s.undo();
    verify(2);
  } finally {
    s.dispose();
  }
});
test('a month-end forecast uses the workbook epoch', () => {
  check(
    'FORECAST.ETS(43981,{2;4;6;8},{43860;43889;43920;43950})',
    10,
    undefined,
    0,
    undefined,
    true
  );
  refuse('FORECAST.ETS(45442,{2;4;6;8},{45322;45351;45382;45412})', 'function-not-calculated');
  refuse('FORECAST.ETS.STAT({2;4;6;8},{45322;45351;45382;45412},8)', 'function-not-calculated');
});
test('an unresolved model or off-grid target never replaces an imported result', () => {
  for (const text of [
    'FORECAST.ETS(5.5,{2;4;6;8},{1;2;3;4})',
    'FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},1,0)',
    'FORECAST.ETS.STAT({8;8;8;8},{1;2;3;4},4,0)',
    'FORECAST.ETS(4,{2;3;5},{1;2;3},0)',
  ])
    refuse(text, 'function-not-calculated');
});

test('additive forecasts match direct sums of past errors and future impulse variances', () => {
  const y = [10, 12, 10, 15, 13, 18, 16, 22];
  const series = '{10;12;10;15;13;18;16;22},{1;2;3;4;5;6;7;8}';
  const alpha = 0.207000732421875,
    beta = 0.0997314453125;
  const errors: number[] = [];
  // A previous innovation at t contributes alpha + (k - t) beta at k.
  const predict = (k: number) =>
    y[0]! +
    k * (y[1]! - y[0]!) +
    errors.reduce((s, e, i) => s + e * (alpha + (k - i - 1) * beta), 0);
  let absolute = 0,
    proportional = 0,
    changes = 0;
  for (let i = 1; i < y.length; i++) {
    const mean = predict(i);
    const err = y[i]! - mean;
    errors.push(err);
    absolute += Math.abs(err);
    proportional += (2 * Math.abs(err)) / (Math.abs(y[i]!) + Math.abs(mean));
    changes += Math.abs(y[i]! - y[i - 1]!);
  }
  const variance = errors.reduce((s, v) => s + v * v, 0) / errors.length;
  for (const [i, result] of [
    alpha,
    beta,
    0,
    absolute / changes,
    proportional / errors.length,
    absolute / errors.length,
    Math.sqrt(variance),
    1,
  ].entries()) {
    check('FORECAST.ETS.STAT(' + series + ',' + (i + 1) + ',0)', result, undefined, 1e-12);
  }
  for (const h of [1, 2, 12, 60]) {
    let gain = 1;
    for (let j = 1; j < h; j++) gain += (alpha + beta * j) ** 2;
    check(
      'FORECAST.ETS(' + (y.length + h) + ',' + series + ',0)',
      predict(y.length + h - 1),
      undefined,
      1e-10
    );
    check(
      'FORECAST.ETS.CONFINT(' + (y.length + h) + ',' + series + ',0.95,0)',
      1.959963984540054 * Math.sqrt(variance * gain),
      undefined,
      1e-9
    );
  }
});
