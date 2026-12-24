// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5. The extensions below
// store text in x:f (CT_CellFormula, 18.3.1.40). They do not set x:v.
import { expect, test } from 'bun:test';
import { readFormulaInput, moveFormula, qualifyFormula } from '../format.ts';
import type { FormulaScope } from '../references.ts';

function encode(text: string) {
  const read = readFormulaInput(text);
  if (!read.ok) throw Error(text + ' ' + read.problem + ' at ' + read.at);
  return read.text;
}

test('binding inputs use one prefix per declaration, bound reference and call', () => {
  const cases = [
    ['let(x,1,x)', '_xlfn.LET(_xlpm.x,1,_xlpm.x)'],
    ['LAMBDA(x,x+a1)(A2)', '_xlfn.LAMBDA(_xlpm.x,_xlpm.x+A1)(A2)'],
    [
      'LAMBDA(x,y,IF(ISOMITTED(y),x,y))(3,)',
      '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.y))(3,)',
    ],
    [
      'LET(ax,ax,Ay,ax*4,LET(ax,ay+1,ax+Ay))',
      '_xlfn.LET(_xlpm.ax,ax,_xlpm.Ay,_xlpm.ax*4,_xlfn.LET(_xlpm.ax,_xlpm.ay+1,_xlpm.ax+_xlpm.Ay))',
    ],
    [
      'LAMBDA(x,LAMBDA(x,x+1)(x))(x)',
      '_xlfn.LAMBDA(_xlpm.x,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(_xlpm.x))(x)',
    ],
    ['LET( x ,1, x & "x" & Data!x )', '_xlfn.LET( _xlpm.x ,1, _xlpm.x & "x" & Data!x )'],
    [
      'SUM(MAP(A1:A2,{1;2},LAMBDA(x,y,x*y)))',
      'SUM(_xlfn.MAP(A1:A2,{1;2},_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x*_xlpm.y)))',
    ],
    [
      'SUM(BYROW(A1:B4,LAMBDA(v,SUM(v))))',
      'SUM(_xlfn.BYROW(A1:B4,_xlfn.LAMBDA(_xlpm.v,SUM(_xlpm.v))))',
    ],
    [
      'SUM(BYCOL(A1:B4,LAMBDA(v,SUM(v))))',
      'SUM(_xlfn.BYCOL(A1:B4,_xlfn.LAMBDA(_xlpm.v,SUM(_xlpm.v))))',
    ],
    [
      'SUM(MAKEARRAY(2,3,LAMBDA(i,j,i*j)))',
      'SUM(_xlfn.MAKEARRAY(2,3,_xlfn.LAMBDA(_xlpm.i,_xlpm.j,_xlpm.i*_xlpm.j)))',
    ],
    [
      'REDUCE(0,A1:A4,LAMBDA(a,x,a+x))',
      '_xlfn.REDUCE(0,A1:A4,_xlfn.LAMBDA(_xlpm.a,_xlpm.x,_xlpm.a+_xlpm.x))',
    ],
    [
      'SUM(SCAN(,A1:A4,LAMBDA(a,x,a+x)))',
      'SUM(_xlfn.SCAN(,A1:A4,_xlfn.LAMBDA(_xlpm.a,_xlpm.x,_xlpm.a+_xlpm.x)))',
    ],
  ] as const;
  for (const [input, stored] of cases) {
    expect(encode(input)).toBe(stored);
    expect(encode(stored)).toBe(stored);
  }
});

test('translation moves references and keeps bindings in their original scope', () => {
  const raw = 'LET(rate,rate+A1,LAMBDA(rate,rate+$A2)(rate))';
  const stored = encode(raw);
  expect(moveFormula(stored, { rows: 1, cols: 2 })).toEqual({
    ok: true,
    text: encode(raw.replace('A1', 'C2').replace('$A2', '$A3')),
  });
  expect(qualifyFormula(raw, 'S!', new Set(['RATE']))).toEqual({
    ok: true,
    text: 'LET(rate,S!rate+S!A1,LAMBDA(rate,rate+S!$A2)(rate))',
  });
  expect(qualifyFormula(raw, 'S!', new Set(), new Set(['RATE']))).toMatchObject({
    ok: false,
    problem: 'name-rebinds',
  });
  expect(qualifyFormula('LET(rate,1,rate)', 'S!', new Set(), new Set(['RATE']))).toEqual({
    ok: true,
    text: 'LET(rate,1,rate)',
  });
});

test('scope checks still apply to calls and arguments', () => {
  const scope: FormulaScope = {
    sheets: new Set(['S']),
    tables: new Set(),
    names: new Set(['RATE', 'LAMBDA']),
    externals: 0,
  };
  expect(readFormulaInput('LET(rate,S!A1,rate)', scope).ok).toBe(true);
  expect(readFormulaInput('LET(rate,Gone!A1,rate)', scope)).toMatchObject({
    ok: false,
    problem: 'unknown-sheet',
  });
  expect(readFormulaInput('LAMBDA(x,x)(1)', scope)).toMatchObject({
    ok: false,
    problem: 'unsupported-function',
  });
  expect(readFormulaInput('LET(x,1,x)', { ...scope, names: new Set(['_XLPM.X']) })).toMatchObject({
    ok: false,
    problem: 'unsupported-function',
  });
});

test('unknown, unbound, malformed and ambiguous local calls fail before any write', () => {
  for (const formula of ['LET(R,1,R)', 'LET(C,1,C)'])
    expect(readFormulaInput(formula)).toMatchObject({ ok: false, problem: 'r1c1-reference' });
  for (const formula of [
    'LET(1,2,3)',
    'LET(a,1,a,2,a)',
    'LET(a,1,A,2,A)',
    'LET(a,,a)',
    'LET(a,1,)',
    'LET(A1,1,A1)',
    'LET(S!a,2,a)',
    'LET((a),2,a)',
    'LET(a+b,2,a)',
    'LET(a,1,b,2)',
    'LET(_xlpm.A1,1,_xlpm.A1)',
    'LET(a,1,UNKNOWN(a))',
    'LET(a,1,_xlpm.b)',
    'LET(a,1,ISOMITTED(a))',
    'LET(a,1,a)+_xlpm.a',
    'ISOMITTED(v)',
    '_xlfn._xlfn.LET(x,1,x)',
    'LAMBDA(x,x)',
    'LAMBDA(a,a,a)(3,4)',
    'LAMBDA(a,a)(1,2)',
    'LAMBDA(a,a)()',
    'LAMBDA(a,_xlpm.a)(_xlpm.a)',
    'LAMBDA(x,ISOMITTED(y))(1)',
    'LAMBDA(a,ISOMITTED(a+1))(2)',
    'SUM(MAP(A1,A2,LAMBDA(x,x)))',
    'MAP(A1,LAMBDA(x,x)+1)',
    'BYCOL(A1,LAMBDA(x,y,x+y))',
    'MAP(A1,LAMBDA(x,x)(1))',
    'REDUCE(2,A1,LAMBDA(x,x))',
    'MAKEARRAY(2,3,fn)',
    'LET(CALL,LAMBDA(x,x),CALL(2))',
    'LET(WEBSERVICE,3,WEBSERVICE)',
    '_xlpm.x(1)',
  ])
    expect([formula, readFormulaInput(formula)]).toMatchObject([
      formula,
      { ok: false, problem: 'unsupported-function' },
    ]);
});

test('binding limits include the stored prefixes', () => {
  const variables = (n: number) =>
    'LET(' + Array.from({ length: n }, (_, i) => 'v_' + i + ',1,').join('') + 'v_0)';
  expect(readFormulaInput(variables(126)).ok).toBe(true);
  expect(readFormulaInput(variables(127))).toMatchObject({
    ok: false,
    problem: 'unsupported-function',
  });
  const long = 'LET(local,1,' + Array(1100).fill('local').join('+') + ')';
  expect(readFormulaInput(long)).toMatchObject({ ok: false, problem: 'too-long' });
});
