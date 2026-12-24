// ECMA-376 Part 1, 18.17.2.4 and 18.3.1.40 (x:f, CT_CellFormula).
import { expect, test } from 'bun:test';
import { moveCopiedFormula, readFormulaInput } from '../format.ts';

test('fixed conversions translate cell references and keep quoted codes and optional slots', () => {
  const text = 'EUROCONVERT(A2,"frf","DEM",,3)';
  for (const input of ['euroconvert(a2,"frf","DEM",,3)', text, '_xlfn.' + text])
    expect(readFormulaInput(input)).toEqual({ ok: true, text });
  expect(moveCopiedFormula(text, { rows: 1, cols: 2 })).toEqual({
    ok: true,
    text: 'EUROCONVERT(C3,"frf","DEM",,3)',
  });
});

test('only checked conversion calls can be entered', () => {
  for (const text of [
    'EUROCONVERT(A1,B2)',
    'EUROCONVERT(A1,,B2)',
    'EUROCONVERT(A1,B2,C3,,3,0)',
    'EUROCONVERT(A1,B2,C3)(A1)',
    '_xlfn._xlfn.EUROCONVERT(A1,B2,C3)',
    'EUROCONVERT(WEBSERVICE(A1),B2,C3)',
  ])
    expect(readFormulaInput(text).ok).toBe(false);
  expect(
    readFormulaInput('EUROCONVERT(A1,B2,C3)', {
      names: new Set(['EUROCONVERT']),
      sheets: new Set(),
      tables: new Set(),
      externals: 0,
    })
  ).toMatchObject({ ok: false, problem: 'unsupported-function' });
});
