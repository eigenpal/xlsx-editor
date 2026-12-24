// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.3.1.40 (x:f, CT_CellFormula).
import { expect, test } from 'bun:test';
import { readFormulaInput, qualifyFormula, moveCopiedFormula } from '../format.ts';

test('a callback has its own slot before the optional fields', () => {
  const text = '_xlfn.GROUPBY(A2:A4,B2:B4,SUM,0,0)';
  expect(readFormulaInput('groupby(a2:a4,b2:b4,sum,0,0)')).toEqual({ ok: true, text });
  expect(readFormulaInput(text)).toEqual({ ok: true, text });
  expect(qualifyFormula(text, 'Src!', new Set(['SUM']))).toEqual({
    ok: true,
    text: '_xlfn.GROUPBY(Src!A2:A4,Src!B2:B4,SUM,0,0)',
  });
  expect(moveCopiedFormula(text, { rows: 2, cols: 1 })).toEqual({
    ok: true,
    text: '_xlfn.GROUPBY(B4:B6,C4:C6,SUM,0,0)',
  });
  const pivot = '_xlfn.PIVOTBY(A1,B1,D1,_xlfn.LAMBDA(_xlpm.item,SUM(_xlpm.item)),0,0,,0)';
  expect(readFormulaInput('pivotby(a1,b1,d1,lambda(item,SUM(item)),0,0,,0)')).toEqual({
    ok: true,
    text: pivot,
  });
  expect(readFormulaInput(pivot)).toEqual({ ok: true, text: pivot });
});
test('the callback slot cannot invoke arbitrary workbook functions or reuse an active name', () => {
  for (const text of [
    'GROUPBY(A1,B1)',
    'GROUPBY(A1,B1,WEBSERVICE)',
    'GROUPBY(A1,,SUM)',
    'GROUPBY(A1,B1,SUM+1)',
    'PIVOTBY(A1,B1,C1,SUM(A1))',
    'GROUPBY(A1,B1,Sheet1!SUM)',
    'GROUPBY(A1,B1,LAMBDA(1))',
    'GROUPBY(A1,B1,LAMBDA(a,b,d,a+b+d))',
    'PIVOTBY(A1,B1,C1,LAMBDA(v,v)(1))',
    'LET(sum,3,GROUPBY(A1,B1,sum))',
    'GROUPBY(A1,B1,SUM,0,0,1,1,1,1)',
  ])
    expect(readFormulaInput(text).ok, text).toBe(false);
  expect(
    readFormulaInput('GROUPBY(A1,B1,SUM)', {
      names: new Set(['SUM']),
      sheets: new Set(),
      tables: new Set(),
      externals: 0,
    })
  ).toMatchObject({ ok: false, problem: 'unsupported-function' });
});
