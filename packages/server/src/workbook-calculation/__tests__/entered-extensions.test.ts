/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A new x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) holds its checked
// x:f (CT_CellFormula, 18.3.1.40) before a server request writes
// the matching x:v (ST_Xstring, 18.3.1.96).
import { expect, test } from 'bun:test';
import { checkEntered } from './check-entered';
import { session, workbook } from './writer-functions';

test('new lookup, selection and sort calls survive calculation and reopen', () => {
  checkEntered(
    'xlookup(2,Inputs!B2:B4,Inputs!C2:C4,,0)',
    '_xlfn.XLOOKUP(2,Inputs!B2:B4,Inputs!C2:C4,,0)',
    9
  );
  checkEntered(
    'sum(filter(Inputs!C2:C4,Inputs!B2:B4>0,0))',
    'SUM(_xlfn._xlws.FILTER(Inputs!C2:C4,Inputs!B2:B4>0,0))',
    9
  );
  checkEntered(
    'index(sort(unique(Inputs!C2:C4),1,-1),1,1)',
    'INDEX(_xlfn._xlws.SORT(_xlfn.UNIQUE(Inputs!C2:C4),1,-1),1,1)',
    9
  );
});

test('checked text, conditional, statistical and array arguments share one entry path', () => {
  checkEntered(
    'ifna(xmatch(20,Inputs!C2:C4),-1)',
    '_xlfn.IFNA(_xlfn.XMATCH(20,Inputs!C2:C4),-1)',
    -1
  );
  checkEntered('textafter("one-two","-")', '_xlfn.TEXTAFTER("one-two","-")', 'two');
  checkEntered('stdev.p({1;3})', '_xlfn.STDEV.P({1;3})', 1);
  checkEntered('sum(take(sequence(3,2),,1))', 'SUM(_xlfn.TAKE(_xlfn.SEQUENCE(3,2),,1))', 9);
  checkEntered('ifs(FALSE,0,TRUE,2)', '_xlfn.IFS(FALSE,0,TRUE,2)', 2);
});

test('an edit inside the selection mask changes the sum and undo restores it', () => {
  const book = session(workbook('4+4'));
  try {
    book.edit(
      'A1',
      { type: 'formula', text: 'SUM(FILTER(Inputs!C2:C4,Inputs!B2:B4>0,0))' },
      'Result'
    );
    const run = (value: number) => {
      const result = book.run();
      expect(result.counts.evaluations).toBe(1);
      expect(book.read()).toEqual({ kind: 'number', value });
      expect(book.run().counts.evaluations).toBe(0);
    };
    run(9);
    book.edit('B2', { type: 'number', value: 1 }, 'Inputs');
    run(14);
    book.undo();
    run(9);
    book.redo();
    run(14);
  } finally {
    book.dispose();
  }
});
