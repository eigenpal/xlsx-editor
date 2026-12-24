// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.3.1.40 (x:f, CT_CellFormula).
import { expect, test } from 'bun:test';
import { moveCopiedFormula, readFormulaInput, qualifyFormula } from '../format.ts';

test('each forecast extension preserves its argument positions on copy and re-entry', () => {
  for (const [input, copy] of [
    ['FORECAST.ETS(A6,C2:C5,A2:A5,0,,1)', 'FORECAST.ETS(B7,D3:D6,B3:B6,0,,1)'],
    ['FORECAST.ETS.CONFINT(A6,C2:C5,A2:A5,,1,0,4)', 'FORECAST.ETS.CONFINT(B7,D3:D6,B3:B6,,1,0,4)'],
    ['FORECAST.ETS.SEASONALITY(C2:C5,A2:A5)', 'FORECAST.ETS.SEASONALITY(D3:D6,B3:B6)'],
    ['FORECAST.ETS.STAT(C2:C5,A2:A5,8)', 'FORECAST.ETS.STAT(D3:D6,B3:B6,8)'],
  ] as const) {
    const text = '_xlfn.' + input;
    expect(readFormulaInput(input.toLowerCase())).toEqual({ ok: true, text });
    expect(readFormulaInput(text)).toEqual({ ok: true, text });
    expect(moveCopiedFormula(text, { rows: 1, cols: 1 })).toEqual({
      ok: true,
      text: '_xlfn.' + copy,
    });
  }
  expect(qualifyFormula('_xlfn.FORECAST.ETS(A6,C2:C5,A2:A5)', 'Source!', new Set())).toEqual({
    ok: true,
    text: '_xlfn.FORECAST.ETS(Source!A6,Source!C2:C5,Source!A2:A5)',
  });
});

test('a missing observation, timeline or statistic is refused at entry', () => {
  for (const input of [
    'FORECAST.ETS(A6,C2:C5)',
    'FORECAST.ETS(A6,,A2:A5)',
    'FORECAST.ETS.CONFINT(,C2:C5,A2:A5)',
    'FORECAST.ETS.STAT(C2:C5,A2:A5,,1)',
    'FORECAST.ETS.SEASONALITY(C2:C5,A2:A5,0,1,2)',
    'FORECAST.ETS(6,C2:C5,A2:A5,0,1,1,2)',
    'FORECAST.ETS.CONFINT(A6,C2:C5,A2:A5,0.95,1,1,1,1)',
    'FORECAST.ETS.NEXT(A6,C2:C5,A2:A5)',
  ])
    expect(readFormulaInput(input).ok, input).toBe(false);
});
