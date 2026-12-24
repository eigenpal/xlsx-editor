// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5. Store checked calls
// in x:f (CT_CellFormula, 18.3.1.40). Do not change quoted path text.
import { expect, test } from 'bun:test';
import { readFormulaInput } from '../format.ts';

test('local text calls keep their spelling through a second edit', () => {
  for (const [input, stored] of [
    ['dbcs(a1)', 'DBCS(A1)'],
    ['encodeurl(b3)', '_xlfn.ENCODEURL(B3)'],
    ['FilterXml(a2,"//T/@Value")', '_xlfn.FILTERXML(A2,"//T/@Value")'],
    ['LET(item,A1,ENCODEURL(item))', '_xlfn.LET(_xlpm.item,A1,_xlfn.ENCODEURL(_xlpm.item))'],
  ] as const) {
    expect(readFormulaInput(input)).toEqual({ ok: true, text: stored });
    expect(readFormulaInput(stored)).toEqual({ ok: true, text: stored });
  }
});
test('local text calls reject missing arguments, unknown functions and invocation', () => {
  for (const text of [
    'DBCS()',
    'ENCODEURL(A1,1)',
    'FILTERXML(A1,)',
    'FILTERXML(,B1)',
    'FILTERXML(A1)',
    'ENCODEURL(A1)(B1)',
    '_xlfn._xlfn.FILTERXML(A1,B1)',
    'ENCODEURL(WEBSERVICE(A1))',
    'FILTERXMLX(A1,B1)',
  ])
    expect(readFormulaInput(text).ok).toBe(false);
  for (const name of ['ENCODEURL', '_XLFN.ENCODEURL'])
    expect(
      readFormulaInput('ENCODEURL(A1)', {
        names: new Set([name]),
        sheets: new Set(),
        tables: new Set(),
        externals: 0,
      })
    ).toMatchObject({ ok: false, problem: 'unsupported-function' });
});
