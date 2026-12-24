// ECMA-376 Part 1, 18.17.2.4 and 18.3.1.40 (x:f, CT_CellFormula).
// An editor checks the calls, without evaluating any pattern.
import { test, expect } from 'bun:test';
import { readFormulaInput } from '../format.ts';

test('pattern calls preserve captures, quoted paths and empty options', () => {
  for (const [input, stored] of [
    [
      'textjoin("/",TRUE,regexextract(a1,"[0-9]+",1))',
      '_xlfn.TEXTJOIN("/",TRUE,_xlfn.REGEXEXTRACT(A1,"[0-9]+",1))',
    ],
    ['regextest(a1,"^\\d+$")', '_xlfn.REGEXTEST(A1,"^\\d+$")'],
    ['regexextract(b2,"([a-z]+)",,1)', '_xlfn.REGEXEXTRACT(B2,"([a-z]+)",,1)'],
    ['regexreplace(c3,"(a)(b)","$2$1",-1,1)', '_xlfn.REGEXREPLACE(C3,"(a)(b)","$2$1",-1,1)'],
  ] as const) {
    expect(readFormulaInput(input)).toEqual({ ok: true, text: stored });
    expect(readFormulaInput(stored)).toEqual({ ok: true, text: stored });
  }
});
test('an omitted required argument or extra option prevents the edit', () => {
  for (const input of [
    'TEXTJOIN("/",TRUE,A1,)',
    'REGEXTEST(A1)',
    'REGEXTEST(A1,"x",0,1)',
    'REGEXEXTRACT(A1,,1)',
    'REGEXREPLACE(A1,"x",,1)',
    'REGEXREPLACE(,"a","b")',
    'REGEXTEST(A1,"a")(B1)',
  ])
    expect(readFormulaInput(input).ok).toBe(false);
});
