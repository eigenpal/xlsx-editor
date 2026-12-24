/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.3.1.40 (x:f, CT_CellFormula).
import { test, expect } from 'bun:test';
import { checkEntered } from './check-entered';
import { c, row, refuse, session, workbook } from './writer-functions';

test('explicit calculations persist the grouped value and preserve callback spelling', () => {
  checkEntered(
    'INDEX(groupby({1;2;1},Inputs!B5:B7,sum,0,0),1,2)',
    'INDEX(_xlfn.GROUPBY({1;2;1},Inputs!B5:B7,SUM,0,0),1,2)',
    12
  );
  checkEntered(
    'INDEX(pivotby({1;1;2},{1;2;1},{3;4;5},LAMBDA(item,SUM(item)),0,0,,0),2,3)',
    'INDEX(_xlfn.PIVOTBY({1;1;2},{1;2;1},{3;4;5},_xlfn.LAMBDA(_xlpm.item,SUM(_xlpm.item)),0,0,,0),2,3)',
    4
  );
});
test('a group key and a source amount each invalidate the result', () => {
  const s = session(
    workbook('INDEX(GROUPBY(Inputs!B4:B6,Inputs!C4:C6,SUM,0,0,,{TRUE;TRUE;TRUE}),1,2)')
  );
  try {
    const expectValue = (n: number) => {
      expect(s.run().result.complete).toBe(true);
      expect(s.read()).toEqual({ kind: 'number', value: n });
    };
    expectValue(9);
    s.edit('B5', { type: 'number', value: 2 }, 'Inputs');
    expectValue(20);
    s.edit('C4', { type: 'number', value: 15 }, 'Inputs');
    expectValue(26);
    s.undo();
    expectValue(20);
    s.undo();
    expectValue(9);
  } finally {
    s.dispose();
  }
});
test('a sparse full-height filter preserves selected row order and recalculates on edits', () => {
  const records = [
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 1), c('B1', 9), c('C1', true), c('D1', 2)]) +
        row(55555, [c('A55555', 1), c('B55555', 4), c('C55555', false), c('D55555', 2)]) +
        row(1048576, [c('A1048576', 1), c('B1048576', 7), c('C1048576', true), c('D1048576', 2)]),
    },
  ];
  for (const expression of [
    'INDEX(GROUPBY(Inputs!A:A,Inputs!B:B,SUM,0,0,,Inputs!C:C),1,2)',
    'INDEX(PIVOTBY(Inputs!A:A,Inputs!D:D,Inputs!B:B,SUM,0,0,,0,,Inputs!C:C),2,2)',
  ]) {
    const s = session(workbook(expression, records));
    try {
      const value = (n: number) => {
        const a = s.run();
        expect(a.result.complete).toBe(true);
        expect(a.counts.visits).toBeLessThan(4000);
        expect(s.read()).toEqual({ kind: 'number', value: n });
      };
      value(16);
      s.edit('C55555', { type: 'boolean', value: true });
      value(20);
      s.undo();
      value(16);
      s.redo();
      value(20);
      s.edit('B1048576', { type: 'number', value: 11 });
      value(24);
      const reopened = session(s.save().bytes);
      try {
        expect(reopened.stored()).toMatchObject({ stored: { kind: 'number', value: 24 } });
        expect(reopened.run({ kind: 'rebuild' }).result.complete).toBe(true);
        expect(reopened.read()).toEqual({ kind: 'number', value: 24 });
      } finally {
        reopened.dispose();
      }
    } finally {
      s.dispose();
    }
  }
});
test('a large reference, an excessive cross table and unverified callbacks publish no partial output', () => {
  for (const text of [
    'SUM(GROUPBY(Inputs!A1:A1048576,Inputs!B1:B1048576,SUM,0,0))',
    'SUM(PIVOTBY(SEQUENCE(400),SEQUENCE(400),SEQUENCE(400),SUM,0,0,,0))',
    'SUM(GROUPBY({1;2},{5;6},LAMBDA(arg,SEQUENCE(2)),0,0))',
    'SUM(PIVOTBY({1;2},{2;2},{1;2},WEBSERVICE,0,0,,0))',
  ])
    refuse(text, 'function-not-calculated');
});
