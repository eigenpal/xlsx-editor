/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, x:definedName (CT_DefinedName, 18.2.5), 18.17.2.4,
// 18.17.2.5 and 18.17.2.7. A binding must not create a workbook name.
// Local function tests use only fixed workbooks and explicit calculations.
import { expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { GraphBudget } from '../budget';
import { c, row, f, expected, session, manual, refuse, workbook } from './writer-functions';

test('a local variable shadows a defined name only after its initializer', () => {
  const bytes = buildXlsx({
    calcPr: 'calcMode="manual" fullCalcOnLoad="1" calcCompleted="0"',
    definedNames:
      '<definedName name="factor">Inputs!$A$1</definedName><definedName name="self">Result!$A$1</definedName>',
    sheets: [
      { name: 'Inputs', rows: row(1, [c('A1', 3), c('B1', 4)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'LET(self,8,self+1)'),
          f('B1', 'LET(factor,factor+1,factor*2)'),
          f('C1', 'LET(factor,Inputs!B1,factor*5)'),
          f('D1', 'LET(get,LAMBDA(factor,factor+1),get(4))'),
          f('E1', 'LAMBDA(factor,factor+1)(factor)'),
        ]),
      },
    ],
  });
  const book = session(bytes);
  function read() {
    return ['A1', 'B1', 'C1', 'D1', 'E1'].map((key) => book.read(key));
  }
  expect(book.run().result.complete).toBe(true);
  expect(read()).toEqual([9, 8, 20, 5, 4].map(expected));
  book.edit('A1', { type: 'number', value: 7 });
  expect(book.run().counts.evaluations).toBe(2);
  expect(read()).toEqual([9, 16, 20, 5, 8].map(expected));
  book.edit('B1', { type: 'number', value: 2 });
  expect(book.run().counts.evaluations).toBe(1);
  expect(read()).toEqual([9, 16, 10, 5, 8].map(expected));
  const saved = book.save();
  expect(saved.incomplete).toBe(false);
  const copy = session(saved.bytes);
  expect(copy.run({ kind: 'rebuild' }).result.complete).toBe(true);
  for (const key of ['A1', 'B1', 'C1', 'D1', 'E1']) expect(copy.read(key)).toEqual(book.read(key));
  copy.dispose();
  book.dispose();
});

test('a branch in a local function replaces its reads after an edit and undo', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', true), c('B1', 7), c('C1', 14)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'LET(chooseOne,LAMBDA(flag,IF(flag,Inputs!B1,Inputs!C1)),chooseOne(Inputs!A1))'),
          f('B1', 'A1*2'),
        ]),
      },
    ])
  );
  expect(book.run().result.complete).toBe(true);
  expect(book.read('B1')).toEqual(expected(14));
  book.edit('C1', { type: 'number', value: 23 });
  expect(book.run().counts.evaluations).toBe(0);
  book.edit('A1', { type: 'boolean', value: false });
  expect(book.run().result.complete).toBe(true);
  expect(book.read('B1')).toEqual(expected(46));
  book.edit('B1', { type: 'number', value: 19 });
  expect(book.run().counts.evaluations).toBe(0);
  book.undo();
  book.undo();
  expect(book.run().result.complete).toBe(true);
  expect(book.read('B1')).toEqual(expected(14));
  book.redo();
  expect(book.run().result.complete).toBe(true);
  expect(book.read('B1')).toEqual(expected(46));
  book.dispose();
});

test('the writer preserves an immediate call on edit, undo, redo and save', () => {
  const book = session(workbook('2+2', []));
  book.run();
  const formula = '_xlfn.LAMBDA(_xlpm.value,_xlpm.value+1)(6)';
  book.edit('A1', { type: 'formula', text: formula }, 'Result');
  expect(book.run().result.complete).toBe(true);
  expect(book.read()).toEqual(expected(7));
  book.undo();
  book.run();
  expect(book.read()).toEqual(expected(4));
  book.redo();
  book.run();
  const copy = session(book.save().bytes);
  expect(copy.stored()).toMatchObject({ text: formula, stored: expected(7) });
  copy.dispose();
  book.dispose();
});

test('the writer checks each entered local call and saves its calculated result only on request', () => {
  for (const [input, answer] of [
    ['LET(x,1,x)', 1],
    ['let(net,Inputs!A1,lambda(tax,net+tax)(2))', 7],
    ['LAMBDA(x,y,IF(ISOMITTED(y),x,y))(4,)', 4],
    ['SUM(MAP(Inputs!A1:B1,LAMBDA(x,x+1)))', 10],
    ['SUM(MAKEARRAY(2,3,LAMBDA(i,j,i*j)))', 18],
    ['REDUCE(0,Inputs!A1:B1,LAMBDA(a,x,a+x))', 8],
    ['SUM(SCAN(0,Inputs!A1:B1,LAMBDA(a,x,a+x)))', 13],
    ['SUM(BYROW(Inputs!A1:B1,LAMBDA(v,SUM(v))))', 8],
    ['SUM(BYCOL(Inputs!A1:B1,LAMBDA(v,SUM(v))))', 8],
  ] as const) {
    const book = session(
      workbook('4+4', [{ name: 'Inputs', rows: row(1, [c('A1', 5), c('B1', 3)]) }])
    );
    book.edit('A1', { type: 'formula', text: input }, 'Result');
    const stored = book.stored();
    if (stored.kind !== 'formula') throw Error(input);
    expect(stored.stored).toBeNull();
    expect(stored.text).toContain('_xlfn.');
    expect(stored.text).toContain('_xlpm.');
    expect(stored.text).not.toContain('_xlfn._xlfn.');
    expect(stored.text).not.toContain('_xlpm._xlpm.');
    expect(() => book.save()).toThrow('calculation-required');
    const pending = session(book.save('stale-save').bytes);
    expect(pending.stored()).toEqual(stored);
    expect(pending.ledger.published()).toBeNull();
    pending.dispose();
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(expected(answer));
    const copy = session(book.save().bytes);
    expect(copy.stored()).toMatchObject({ text: stored.text, stored: expected(answer) });
    expect(copy.run({ kind: 'rebuild' }).result.complete).toBe(true);
    expect(copy.read()).toEqual(expected(answer));
    copy.dispose();
    book.dispose();
  }
});

test('a callback has one scalar result per position and no implicit output cells', () => {
  for (const formula of [
    'LET(z,SEQUENCE(2),z)',
    'LET(z,{1,2},z*2)',
    'LAMBDA(x,x)(SEQUENCE(2))',
    'LAMBDA(x,{1,2})(3)',
    'LAMBDA(xx,xx)(Rates!A1:E1)',
  ])
    refuse(formula, 'outside-subset');
  for (const formula of [
    'MAP({1,2},LAMBDA(x,x))',
    'SUM(MAP({1,2},LAMBDA(x,SEQUENCE(2))))',
    'SUM(BYROW({1,2},LAMBDA(v,v)))',
  ])
    refuse(formula, 'function-not-calculated');
});

test('an invalid declaration, missing body or unbounded recursion cannot replace an imported value', () => {
  for (const formula of [
    'LET(x,1,x,2,x)',
    'LET(A1,2,A1)',
    'LAMBDA(x,x)',
    'LAMBDA(a,a,a)(1,2)',
    'LET(fn,LAMBDA(x,fn(x)),fn(1))',
    'LET(CALL,LAMBDA(x,x),CALL(1))',
    'LET(fn,LAMBDA(a,fn(a+1)),fn(7))',
    'LET(v,2,ISOMITTED(Inputs!A1))',
  ])
    refuse(formula, 'function-not-calculated');
});

test('a skipped body consumes no range and a sparse column needs no dense array', () => {
  const book = session(
    workbook('SUM(BYCOL(Inputs!A:B,LAMBDA(col,SUM(col))))', [
      { name: 'Inputs', rows: row(1, [c('A1', 1)]) + row(1048576, [c('B1048576', 8)]) },
    ])
  );
  expect(book.run().counts.steps).toBeLessThan(100);
  expect(book.read()).toEqual(expected(9));
  book.dispose();
  const skipped = session(workbook('IF(TRUE,4,SUM(MAKEARRAY(1048576,16384,LAMBDA(i,j,i*j))))', []));
  expect(skipped.run().counts.steps).toBeLessThan(10);
  expect(skipped.read()).toEqual(expected(4));
  skipped.dispose();
});

test('the result of a repeated callback stays stable within a seeded run', () => {
  const book = session(workbook('SUM(MAP({1,2,3},LAMBDA(x,RAND())))', []));
  // A time alone cannot provide the host seed for RAND (18.17.7.267).
  expect(book.run(undefined, undefined, 52).result.complete).toBe(false);
  expect(book.read()).toMatchObject({ kind: 'unsupported' });
  const draw = (seed: number) => {
    expect(book.run(undefined, undefined, undefined, seed).result.complete).toBe(true);
    return book.read();
  };
  const first = draw(52);
  expect(first.kind).toBe('number');
  expect(draw(53)).not.toEqual(first);
  expect(draw(52)).toEqual(first);
  book.dispose();
});

test('large callbacks cannot write a value or exceed the job limit', () => {
  for (const formula of [
    'SUM(MAKEARRAY(1048576,16384,LAMBDA(i,j,i*j)))',
    'REDUCE(0,Inputs!A:A,LAMBDA(total,x,total+x))',
    'SUM(SCAN(0,Inputs!A:A,LAMBDA(total,x,total+x)))',
  ]) {
    // A call that cannot fit its allowance has no result. Preserve the
    // imported x:v (ST_Xstring, 18.3.1.96) and mark the saved file incomplete.
    refuse(formula, 'work-limit');
    // If the whole job runs out of visits, no generation can be published.
    const book = session(workbook(formula));
    expect(() => book.run(undefined, new GraphBudget({ visits: 2 }))).toThrow('work-limit');
    expect(book.ledger.published()).toBeNull();
    book.dispose();
  }
});
